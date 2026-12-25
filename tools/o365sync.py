# -*- coding: utf-8 -*-
# SPDX-License-Identifier: AGPL-3.0-or-later
# SPDX-FileCopyrightText: 2026 Future Edge Technology Inc (HubMail)
"""Office365 -> HubMail mailbox sync engine (Phase 1: one-way download).

Per connected account, every pass:
  1. refresh the OAuth access token (rotate + re-seal the refresh token)
  2. enumerate Graph mail folders -> mirror them under an "Office 365" folder (pyexmdb)
  3. per folder, Graph delta -> message ids not already in the ledger (full folder, paged via
     @odata.nextLink -- NEVER $top, which caps a delta at ~one page; see iterMessageDelta)
  4. download each message's MIME ($value) CONCURRENTLY, then inject in batches of one
     `gromox-eml2mt | gromox-mt2exm` run (the proven PST-import pipeline); a large mailbox's
     first sync is 100k+ messages, so batching + concurrency keeps the backfill to hours
  5. record ledger PER BATCH (so an interrupted backfill resumes without duplicating) +
     persist delta cursors + lastSyncAt

Run one pass:   python3 -m tools.o365sync --once
Run as daemon:  python3 -m tools.o365sync --loop --interval 300

INTEGRATION POINTS (resolved live against the deployed gromox binaries, 2026-12-24):
  * folder placement: `gromox-mt2exm -B <folder id VALUE>` (== gcToValue of the pyexmdb
    folder eid; see _folderBArg). Passing the eid dumps the message into Root -- the earlier
    _ropFolderEID bug.
  * read/unread: gromox-eml2mt never emits PR_MESSAGE_FLAGS, so we splice MSGFLAG_READ into
    the '.mt' archive for already-read mail (see _patchReadFlag); unread mail is left as-is.
  * the worker image carries BOTH the admin-api Python (ORM/pyexmdb) AND the gromox tools
    (eml2mt/mt2exm) and reaches exmdb -- it runs as a supervisord program in the core image.
"""

import logging
import os
import subprocess
import time

logger = logging.getLogger("o365sync")

# gromox tool paths (overridable via env for the worker image)
EML2MT = os.environ.get("GROMOX_EML2MT", "/usr/sbin/gromox-eml2mt")
MT2EXM = os.environ.get("GROMOX_MT2EXM", "/usr/sbin/gromox-mt2exm")
MIRROR_ROOT = "Office 365"

# GXMT ('.mt') archive constants, used to stamp read-state on already-read mail; see
# _patchReadFlag. gromox-eml2mt never emits PR_MESSAGE_FLAGS, so without this every synced
# message lands unread.
_GXMT_MAGIC = b"GXMT0005"
_GXMT_OBJ_MESSAGE = 5            # MAPI_MESSAGE frame objtype
_PR_MESSAGE_FLAGS = 0x0E070003  # PT_LONG
_MSGFLAG_READ = 0x1
_MSGFLAG_UNMODIFIED = 0x2

# Backfill tuning (a full first sync of a large mailbox can be 100k+ messages, so we fetch
# MIME concurrently and inject in batches of one eml2mt|mt2exm run; the idempotency ledger is
# committed per batch so an interrupted backfill resumes without re-injecting duplicates).
_BATCH = int(os.environ.get("O365_BATCH", "100"))               # messages per eml2mt|mt2exm run
_MIME_CONC = int(os.environ.get("O365_MIME_CONCURRENCY", "8"))  # concurrent Graph $value fetches
_DELTA_PAGE = int(os.environ.get("O365_DELTA_PAGESIZE", "100")) # Graph delta maxpagesize
_TOKEN_MAX_AGE = int(os.environ.get("O365_TOKEN_MAX_AGE", "2400"))  # refresh access token after Ns

# Push lane (Graph change-notification subscriptions): new mail triggers a webhook -> the BFF
# sets the account's dirty flag -> the daemon syncs it within _PUSH_POLL seconds (vs a full
# delta sweep every O365_INTERVAL). _SUB_RENEW_WINDOW: renew a subscription this long before it
# expires (Graph caps message subscriptions at ~2.9 days, so renew well inside that).
_PUSH_POLL = int(os.environ.get("O365_PUSH_POLL", "15"))                   # dirty-scan cadence (s)
_SUB_RENEW_WINDOW = int(os.environ.get("O365_SUB_RENEW_WINDOW", "86400"))  # renew if expiring within (s)

# Reverse lane (HubMail -> Graph write-back): drain this many queued ops per account per tick,
# and give up on a single op after this many transient failures (then mark it 'failed').
_REVERSE_BATCH = int(os.environ.get("O365_REVERSE_BATCH", "50"))
_REVERSE_MAX_ATTEMPTS = int(os.environ.get("O365_REVERSE_MAX_ATTEMPTS", "5"))


# --- token ------------------------------------------------------------------

def _appForUser(user):
    """The org's (per-domain) BYO Entra app creds, or None if the domain isn't configured."""
    from orm.office365 import O365DomainConfig
    cfg = O365DomainConfig.query.filter(O365DomainConfig.domainID == user.domainID).first()
    if cfg is None or not cfg.ready():
        return None
    return {"clientID": cfg.clientID, "clientSecret": cfg.getClientSecret(),
            "tenantID": cfg.tenantID, "scopes": cfg.scopes or None}


def _accessToken(acct, app):
    """Refresh and return an access token using the account's org app; rotate the stored
    refresh token. On an auth/consent failure, mark the account 'error' and re-raise."""
    from orm import DB
    from tools import office365 as o365
    rt = acct.getRefreshToken()
    if not rt:
        raise o365.O365AuthError("no stored refresh token")
    try:
        tok = o365.refresh(app, rt)
    except o365.O365AuthError as ex:
        acct.status = "error"
        acct.lastError = "re-auth required: " + str(ex)[:250]
        DB.session.commit()
        raise
    if tok.get("refresh_token"):            # Entra rotates refresh tokens
        acct.setRefreshToken(tok["refresh_token"])
        DB.session.commit()
    return tok["access_token"]


# --- folder mirroring (pyexmdb) ---------------------------------------------

def _ipmSubtreeEID():
    from tools.constants import PrivateFIDs
    from tools.rop import makeEidEx
    return makeEidEx(1, PrivateFIDs.IPMSUBTREE)


def _folderBArg(folderEID):
    """Return the argument for `gromox-mt2exm -B` that targets this folder.

    mt2exm -B wants the folder's exmdb id VALUE (the global-counter value); it wraps that
    into an eid_t(1, value) itself (gi_lookup_eid_any_way). pyexmdb's createFolder/findFolder
    hand back the eid, so gcToValue() recovers the value. Verified live 2026-12-24: for a
    folder whose sqlite folder_id is 0x420000, createFolder returns 0x420000000001 and
    `-B 4325376` (== gcToValue -> 0x420000) files the message in that folder. Passing the eid
    itself (the earlier _ropFolderEID bug) makes allocate_message_id RPC-fail or silently
    dumps the message into the Root Container."""
    from tools.rop import gcToValue
    return gcToValue(folderEID)


def _findChild(exmdb, client, name, parentEID):
    try:
        res = client.findFolder(name, parentEID)
        folders = exmdb.FolderList(res).folders
        return folders[0].folderId if folders else None
    except Exception:
        return None


def _ensureFolder(exmdb, client, name, parentEID):
    """Find or create a generic (mail) child folder under parentEID; return its EID."""
    eid = _findChild(exmdb, client, name, parentEID)
    if eid:
        return eid
    # `container` is the IPF class STRING (not a numeric type); see cli/exmdb folderCreate.
    # Requires client.accountID to be set (done in syncAccount) -> used as the domain arg.
    eid = client.createFolder(client.accountID, name, "IPF.Note", "", parentEID)
    if not eid:
        raise RuntimeError("createFolder failed for '{}'".format(name))
    return eid


def _mapFolders(exmdb, client, acct, graphFolders):
    """Mirror the Graph folder tree (mirror mode) under an 'Office 365' root. Returns
    {graphFolderID: localEID}. Parent-before-child ordering via parentFolderId."""
    from orm import DB
    from orm.office365 import O365Folder
    rootEID = _ensureFolder(exmdb, client, MIRROR_ROOT, _ipmSubtreeEID())
    acct.rootFolderEID = str(rootEID)

    byGraphID = {f["id"]: f for f in graphFolders}
    localEID = {}

    def resolve(gid, seen=()):  # place a graph folder, creating ancestors first
        if gid in localEID:
            return localEID[gid]
        f = byGraphID.get(gid)
        if not f or gid in seen:
            return rootEID
        parentGID = f.get("parentFolderId")
        parentEID = resolve(parentGID, seen + (gid,)) if parentGID in byGraphID else rootEID
        eid = _ensureFolder(exmdb, client, f.get("displayName") or "Folder", parentEID)
        localEID[gid] = eid
        row = O365Folder.query.filter(O365Folder.accountID == acct.ID,
                                      O365Folder.graphFolderID == gid).first()
        if row is None:
            row = O365Folder({})
            row.accountID = acct.ID
            row.graphFolderID = gid
            DB.session.add(row)
        row.displayName = f.get("displayName") or ""
        row.localFolderEID = str(eid)
        return eid

    for gid in byGraphID:
        resolve(gid)
    DB.session.commit()
    return localEID


# --- message injection (gromox-eml2mt | gromox-mt2exm) ----------------------

def _patchReadFlag(mt):
    """Splice PR_MESSAGE_FLAGS=(READ|UNMODIFIED) into the message frame of a GXMT ('.mt')
    archive so gromox-mt2exm imports it as READ. gromox-eml2mt never emits PR_MESSAGE_FLAGS,
    so mail otherwise imports unread; gromox folds MSGFLAG_READ into the store's
    messages.read_state column. Verified live 2026-12-24 (read_state=1 for a patched message
    vs 0 for an unpatched one). Returns the archive unchanged if it isn't a recognised
    GXMT0005 stream -- fail-safe: the mail still imports, just unread.

    Layout (doc/mtformat.rst): magic[8], splice u8, public u8, folder-map (u64 size + body),
    namedprop-map (u64 size + body), then frames, each = u64 obj_size then obj_size bytes of
    {objtype u32, nid u64, parent_type u32, parent_fid u64, MESSAGE_CONTENT...}. A
    MESSAGE_CONTENT begins with its TPROPVAL_ARRAY u16 propcount. We insert one 8-byte
    TAGGED_PROPVAL after the count and bump BOTH the propcount and the frame's obj_size."""
    try:
        if mt[:8] != _GXMT_MAGIC:
            return mt
        o = 8 + 1 + 1                                   # magic, splice u8, public u8
        fm = int.from_bytes(mt[o:o+8], "little"); o += 8 + fm      # folder map
        npz = int.from_bytes(mt[o:o+8], "little"); o += 8 + npz    # named-prop map
        while o + 8 <= len(mt):
            oszOff = o
            osz = int.from_bytes(mt[o:o+8], "little"); o += 8
            frame = o
            objtype = int.from_bytes(mt[frame:frame+4], "little")
            if objtype == _GXMT_OBJ_MESSAGE:
                pc = frame + 4 + 8 + 4 + 8              # objtype, nid, parent_type, parent_fid
                propcount = int.from_bytes(mt[pc:pc+2], "little")
                pv = (_PR_MESSAGE_FLAGS.to_bytes(4, "little")
                      + (_MSGFLAG_READ | _MSGFLAG_UNMODIFIED).to_bytes(4, "little"))
                return (mt[:oszOff] + (osz + len(pv)).to_bytes(8, "little")
                        + mt[oszOff+8:pc] + (propcount + 1).to_bytes(2, "little")
                        + pv + mt[pc+2:])
            o = frame + osz
    except Exception as ex:
        logger.warning("read-flag patch skipped: %s", ex)
    return mt


def _countMessageFrames(mt):
    """Count top-level MAPI_MESSAGE frames in a GXMT archive (one per eml2mt --mail input).
    Returns -1 if the stream isn't a recognised GXMT0005 archive."""
    try:
        if mt[:8] != _GXMT_MAGIC:
            return -1
        o = 8 + 1 + 1
        fm = int.from_bytes(mt[o:o+8], "little"); o += 8 + fm
        npz = int.from_bytes(mt[o:o+8], "little"); o += 8 + npz
        n = 0
        while o + 8 <= len(mt):
            osz = int.from_bytes(mt[o:o+8], "little")
            if int.from_bytes(mt[o+8:o+12], "little") == _GXMT_OBJ_MESSAGE:
                n += 1
            o += 8 + osz
        return n
    except Exception:
        return -1


def _patchReadFlags(mt, isReads):
    """Batch variant of _patchReadFlag: for a multi-message GXMT archive (one frame per
    eml2mt --mail input, in argument order), splice PR_MESSAGE_FLAGS|MSGFLAG_READ into every
    MESSAGE frame whose corresponding isReads[i] is True. isReads is aligned to the MESSAGE
    frames in stream order. Returns the archive unchanged (import unread) if it isn't a
    recognised GXMT0005 stream or nothing is marked read."""
    try:
        if mt[:8] != _GXMT_MAGIC or not any(isReads):
            return mt
        o = 8 + 1 + 1
        fm = int.from_bytes(mt[o:o+8], "little"); o += 8 + fm
        npz = int.from_bytes(mt[o:o+8], "little"); o += 8 + npz
        out = bytearray(mt[:o])                       # header (magic, maps) unchanged
        pv = (_PR_MESSAGE_FLAGS.to_bytes(4, "little")
              + (_MSGFLAG_READ | _MSGFLAG_UNMODIFIED).to_bytes(4, "little"))
        fi = 0
        while o + 8 <= len(mt):
            osz = int.from_bytes(mt[o:o+8], "little")
            body = mt[o+8:o+8+osz]
            if int.from_bytes(body[0:4], "little") == _GXMT_OBJ_MESSAGE:
                want = fi < len(isReads) and isReads[fi]
                fi += 1
                if want:
                    pc = 4 + 8 + 4 + 8                 # objtype, nid, parent_type, parent_fid
                    propcount = int.from_bytes(body[pc:pc+2], "little")
                    newbody = (body[:pc] + (propcount + 1).to_bytes(2, "little")
                               + pv + body[pc+2:])
                    out += len(newbody).to_bytes(8, "little") + newbody
                    o += 8 + osz
                    continue
            out += mt[o:o+8+osz]
            o += 8 + osz
        return bytes(out)
    except Exception as ex:
        logger.warning("read-flag patch (batch) skipped: %s", ex)
        return mt


def _inject(username, mime, folderValue=None, isRead=False):
    """Inject one RFC822 message into the user's store. Returns True on success.

    Verified live against the deployed binaries (2026-12-24):
      * gromox-eml2mt takes a FILE argument (not stdin) and needs `--mail` for RFC822; it
        emits a GXMT ('.mt') archive with the message UNANCHORED and no PR_MESSAGE_FLAGS.
      * gromox-mt2exm `-B <folderValue>` files the unanchored message into the folder whose
        exmdb id VALUE is <folderValue> (see _folderBArg; mt2exm wraps it into an eid itself).
      * read/unread: for already-read mail we splice PR_MESSAGE_FLAGS|MSGFLAG_READ into the
        archive (_patchReadFlag) so it imports read; unread mail is left as eml2mt emits it."""
    import tempfile
    tf = None
    try:
        with tempfile.NamedTemporaryFile(prefix="o365-", suffix=".eml", delete=False) as fh:
            fh.write(mime if isinstance(mime, (bytes, bytearray)) else mime.encode("utf-8"))
            tf = fh.name
        try:
            mt = subprocess.check_output([EML2MT, "--mail", tf], stderr=subprocess.PIPE, timeout=180)
        except subprocess.CalledProcessError as ex:
            logger.warning("eml2mt failed for %s: %s", username, (ex.stderr or b"")[:300])
            return False
        if not mt:
            logger.warning("eml2mt produced an empty archive for %s", username)
            return False
        if isRead:
            mt = _patchReadFlag(mt)
        cmd = [MT2EXM, "-u", username]
        if folderValue is not None:
            cmd += ["-B", str(folderValue)]
        p = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        err = p.communicate(mt, timeout=180)[1]
        if p.returncode != 0:
            logger.warning("mt2exm failed for %s: %s", username, (err or b"")[:300])
            return False
        return True
    except Exception as ex:
        logger.warning("inject failed for %s: %s", username, ex)
        return False
    finally:
        if tf:
            try:
                os.remove(tf)
            except OSError:
                pass


def _injectBatch(username, items, folderValue):
    """Inject a batch of messages (ALL into the same folder) in ONE eml2mt|mt2exm run.
    items = list of (mime, isRead). Returns (ok, count). Returns (False, 0) on any tool
    failure OR a frame-count mismatch, so the caller can fall back to per-message injection
    (which keeps the ledger honest and read-state correct even if a batch is malformed)."""
    import tempfile
    if not items:
        return True, 0
    paths = []
    try:
        for mime, _ in items:
            with tempfile.NamedTemporaryFile(prefix="o365b-", suffix=".eml", delete=False) as fh:
                fh.write(mime if isinstance(mime, (bytes, bytearray)) else mime.encode("utf-8"))
                paths.append(fh.name)
        cmd = [EML2MT]
        for p in paths:
            cmd += ["--mail", p]
        try:
            mt = subprocess.check_output(cmd, stderr=subprocess.PIPE, timeout=600)
        except subprocess.CalledProcessError as ex:
            logger.warning("eml2mt(batch=%d) failed: %s", len(items), (ex.stderr or b"")[:300])
            return False, 0
        if not mt:
            return False, 0
        nframes = _countMessageFrames(mt)
        if nframes != len(items):
            logger.warning("eml2mt(batch) frame mismatch %d != %d; per-message fallback",
                           nframes, len(items))
            return False, 0
        mt = _patchReadFlags(mt, [bool(r) for _, r in items])
        cmd = [MT2EXM, "-u", username, "-B", str(folderValue)]
        p = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        err = p.communicate(mt, timeout=900)[1]
        if p.returncode != 0:
            logger.warning("mt2exm(batch=%d) failed: %s", len(items), (err or b"")[:300])
            return False, 0
        return True, len(items)
    except Exception as ex:
        logger.warning("inject batch failed: %s", ex)
        return False, 0
    finally:
        for p in paths:
            try:
                os.remove(p)
            except OSError:
                pass


def _freshAccess(acct, app, tok, force=False):
    """Return a current access token, refreshing (and re-sealing the rotated refresh token)
    when the cached one is older than _TOKEN_MAX_AGE. A full backfill runs for hours, well
    past the ~1h access-token lifetime, so we refresh at folder/page boundaries."""
    if force or (time.time() - tok["ts"] > _TOKEN_MAX_AGE):
        tok["access"] = _accessToken(acct, app)
        tok["ts"] = time.time()
    return tok["access"]


def _fetchMimes(access, items, conc):
    """items = list of (mid, isRead). Fetch each message's MIME ($value) concurrently.
    Returns [(mid, isRead, mime)] for successes in input order; transient failures are dropped
    (retried next pass -- they stay out of the ledger). Honors Retry-After on throttling.
    Re-raises O365AuthError so the caller can refresh the token and retry the page."""
    from concurrent.futures import ThreadPoolExecutor
    from tools import office365 as o365

    def one(it):
        mid, isRead = it
        delay = 0
        for _ in range(5):
            if delay:
                time.sleep(min(delay, 120))
            try:
                return (mid, isRead, o365.messageMime(access, mid))
            except o365.O365AuthError:
                raise
            except o365.O365Throttled as t:
                delay = max(getattr(t, "retryAfter", 10), 5)
            except o365.O365Error as ex:
                logger.warning("fetch MIME %s failed: %s", mid, ex)
                return None
        logger.warning("fetch MIME %s: throttled out", mid)
        return None

    out = []
    with ThreadPoolExecutor(max_workers=max(1, conc)) as pool:
        for r in pool.map(one, items):
            if r is not None:
                out.append(r)
    return out


def _flushBatch(DB, Ledger, acct, username, batch, folderValue, seen):
    """Inject `batch` [(mid, isRead, mime)] into folderValue, ledger the successes, commit.
    Tries one batched eml2mt|mt2exm run first; on failure falls back per-message to isolate
    bad messages. Commits the ledger here (incrementally) so an interrupted backfill resumes
    without duplicating. Returns the count injected."""
    if not batch:
        return 0
    ok, _ = _injectBatch(username, [(mime, isRead) for (_, isRead, mime) in batch], folderValue)
    done = 0
    if ok:
        for (mid, _, _) in batch:
            DB.session.add(Ledger(accountID=acct.ID, msgHash=Ledger.hashID(mid), graphMessageID=mid))
        done = len(batch)
    else:
        for (mid, isRead, mime) in batch:
            if _inject(username, mime, folderValue=folderValue, isRead=isRead):
                DB.session.add(Ledger(accountID=acct.ID, msgHash=Ledger.hashID(mid), graphMessageID=mid))
                done += 1
            else:
                seen.discard(Ledger.hashID(mid))   # let a failed message retry next pass
    DB.session.commit()
    return done


# --- push lane: change-notification subscription ----------------------------

def _parseGraphTime(s):
    """Parse a Graph expirationDateTime (ISO8601 UTC) to a naive-UTC datetime, matching the
    _now() convention used for the TIMESTAMP columns. Returns None if unparseable."""
    from datetime import datetime
    if not s:
        return None
    s = s.replace("Z", "").split(".")[0].split("+")[0]
    try:
        return datetime.strptime(s, "%Y-%m-%dT%H:%M:%S")
    except Exception:
        return None


def _ensureSubscription(acct, access):
    """Create or renew the account's Graph change-notification subscription (the push lane).

    Best-effort and never fatal: any Graph/config failure is logged and retried on the next
    sweep -- the delta poll remains the backstop. Runs at the END of a sync pass with the live
    (just-refreshed) access token, so it also waits out a long first backfill before turning on
    push. Graph validates the notifyURL synchronously, so the BFF endpoint must be live (it is,
    once the webmail BFF carrying /api/o365/notifications is deployed)."""
    from orm import DB
    from tools import office365 as o365
    import secrets
    try:
        notify = o365.notifyURL()
    except o365.O365NotConfigured as ex:
        logger.info("push lane off (%s); delta poll only", ex)
        return
    now = _now()
    exp = acct.subscriptionExpiry
    if acct.subscriptionID and exp is not None and (exp - now).total_seconds() > _SUB_RENEW_WINDOW:
        return                                        # healthy and not near expiry
    try:
        if acct.subscriptionID:                       # try to renew the existing one first
            try:
                sub = o365.renewSubscription(access, acct.subscriptionID)
                acct.subscriptionExpiry = _parseGraphTime(sub.get("expirationDateTime"))
                DB.session.commit()
                return
            except o365.O365Throttled:
                raise
            except o365.O365Error as ex:              # gone/invalid -> drop and recreate below
                logger.info("subscription %s renew failed (%s); recreating",
                            acct.subscriptionID, str(ex)[:120])
                acct.subscriptionID = None
        state = acct.subscriptionState or secrets.token_urlsafe(24)
        sub = o365.createSubscription(access, notify, state)
        acct.subscriptionID = sub.get("id")
        acct.subscriptionState = state
        acct.subscriptionExpiry = _parseGraphTime(sub.get("expirationDateTime"))
        DB.session.commit()
        logger.info("push subscription active for %s (expires %s)", acct.upn, acct.subscriptionExpiry)
    except o365.O365Throttled:
        logger.info("throttled creating subscription for %s; retry next sweep", acct.upn)
    except o365.O365Error as ex:
        logger.warning("subscription ensure failed for %s: %s", acct.upn, str(ex)[:200])


# --- per-account sync -------------------------------------------------------

def syncAccount(acct):
    from orm import DB
    from orm.office365 import O365Folder, O365Ledger
    from orm.users import Users
    from services import Service
    from tools import office365 as o365

    user = Users.query.filter(Users.ID == acct.userID).first()
    if user is None:
        return
    app = _appForUser(user)                           # the org's BYO Entra app
    if app is None:
        acct.status = "error"
        acct.lastError = "domain Office365 app not configured"
        DB.session.commit()
        return
    tok = {"access": _accessToken(acct, app), "ts": time.time()}   # may raise O365AuthError
    access = tok["access"]
    graphFolders = o365.listAllFolders(access)

    with Service("exmdb") as exmdb:
        client = exmdb.user(user)
        client.accountID = user.ID        # _BoundClient needs this (createFolder domain arg)
        localEID = _mapFolders(exmdb, client, acct, graphFolders)

    # Load this account's ledger hashes once (in-memory dedup) instead of a SELECT per message
    # -- a full backfill enumerates 100k+ ids and most are already-synced on later passes.
    seen = set(h for (h,) in DB.session.query(O365Ledger.msgHash)
               .filter(O365Ledger.accountID == acct.ID).all())

    total = 0
    for gid, leid in localEID.items():
        folderValue = _folderBArg(leid)
        frow = O365Folder.query.filter(O365Folder.accountID == acct.ID,
                                       O365Folder.graphFolderID == gid).first()
        delta = frow.deltaLink if frow else None
        finalDelta = None
        pending = []                                  # [(mid, isRead, mime)] awaiting a batch
        for changes, removed, final in o365.iterMessageDelta(access, gid, delta,
                                                             pageSize=_DELTA_PAGE):
            access = _freshAccess(acct, app, tok)     # keep the token alive across a long drain
            new = []
            for ch in changes:
                mid = ch["id"]
                h = O365Ledger.hashID(mid)
                if h in seen:
                    continue
                seen.add(h)                           # claim it now so we don't double-fetch
                new.append((mid, bool(ch.get("isRead"))))
            if new:
                try:
                    pending.extend(_fetchMimes(access, new, _MIME_CONC))
                except o365.O365AuthError:
                    access = _freshAccess(acct, app, tok, force=True)
                    pending.extend(_fetchMimes(access, new, _MIME_CONC))
                while len(pending) >= _BATCH:
                    total += _flushBatch(DB, O365Ledger, acct, user.username,
                                         pending[:_BATCH], folderValue, seen)
                    del pending[:_BATCH]
            if final:
                finalDelta = final
        if pending:
            total += _flushBatch(DB, O365Ledger, acct, user.username, pending, folderValue, seen)
        if finalDelta and frow is not None:
            frow.deltaLink = finalDelta
            frow.lastSyncAt = _now()
        DB.session.commit()

    acct.status = "connected"
    acct.lastError = None
    acct.lastSyncAt = _now()
    DB.session.commit()
    # Turn on / keep alive the push subscription (best-effort). After the first backfill this
    # runs each pass, so new mail then arrives via webhook within seconds instead of a poll.
    _ensureSubscription(acct, _freshAccess(acct, app, tok))
    logger.info("synced %s: %d new message(s)", acct.upn, total)
    return total


def _now():
    from datetime import datetime
    return datetime.utcnow()


# --- pass + daemon ----------------------------------------------------------

def _runAccount(acct):
    """Sync one account with the standard error handling, shared by the full sweep (syncOnce)
    and the push-triggered dirty scan (syncDirty)."""
    from orm import DB
    from tools import office365 as o365
    try:
        syncAccount(acct)
    except o365.O365AuthError:
        logger.warning("account %s needs re-auth; marked error", acct.upn)
    except o365.O365Throttled as t:
        logger.info("throttled on %s; backing off %ss", acct.upn, t.retryAfter)
        time.sleep(min(t.retryAfter, 120))
    except Exception:
        logger.exception("sync failed for account %s", getattr(acct, "upn", "?"))
        try:
            acct.lastError = "sync error (see logs)"
            DB.session.commit()
        except Exception:
            DB.session.rollback()


def syncOnce():
    """Backstop: full delta sweep of every connected account (also drives subscription
    create/renew via syncAccount)."""
    from orm.office365 import O365Account
    from tools import office365 as o365
    if not o365.configured():
        logger.info("office365 not configured; nothing to sync")
        return
    accounts = O365Account.query.filter(O365Account.status == "connected").all()
    logger.info("o365 sync pass: %d connected account(s)", len(accounts))
    for acct in accounts:
        _runAccount(acct)


def syncDirty():
    """Push lane: sync only the accounts a Graph notification flagged (sync_requested_at set).
    The flag is cleared BEFORE the sync (claimed), so a notification arriving mid-sync re-flags
    the account and we catch it next tick -- a redundant delta pass is cheap and ledger-deduped.
    Returns the number of accounts synced."""
    from orm import DB
    from orm.office365 import O365Account
    from tools import office365 as o365
    if not o365.configured():
        return 0
    accounts = O365Account.query.filter(O365Account.status == "connected",
                                        O365Account.syncRequestedAt.isnot(None)).all()
    for acct in accounts:
        acct.syncRequestedAt = None            # claim; a notification during the sync re-sets it
        DB.session.commit()
        logger.info("push: new-mail notification for %s", acct.upn)
        _runAccount(acct)
    return len(accounts)


# --- reverse lane: write queued HubMail actions back to O365 ----------------

class _ReverseSkip(Exception):
    """A reverse op that can never succeed (message not in O365, destination unmapped, unknown
    op) -- mark it 'failed' with the reason and do NOT retry."""


def _resolveDestFolder(acct, destName):
    """Map a move destination (the folder's display name, sent by the BFF) to a Graph folder id
    via the O365Folder mirror map. Falls back to a Graph well-known name. Returns None if the
    name is unmapped or ambiguous (v1 keys on display name; see the design doc's move caveat)."""
    if not destName:
        return None
    from orm.office365 import O365Folder
    WELL_KNOWN = {"inbox", "archive", "deleteditems", "sentitems", "drafts", "junkemail"}
    rows = (O365Folder.query
            .filter(O365Folder.accountID == acct.ID, O365Folder.displayName == destName)
            .all())
    if len(rows) == 1 and rows[0].graphFolderID:
        return rows[0].graphFolderID
    if destName.lower() in WELL_KNOWN:
        return destName.lower()
    return None


def _applyReverse(access, acct, op):
    """Apply one reverse op to O365 via Graph. Raises _ReverseSkip (terminal), O365AuthError
    (scope/consent), O365Throttled, or O365Error (transient)."""
    import json
    from tools import office365 as o365
    args = json.loads(op.args or "{}")
    gid = o365.findMessageIDByInternetID(access, op.internetMessageID)
    if not gid:
        raise _ReverseSkip("message not found in O365 mailbox")
    if op.op == "read":
        o365.setMessageRead(access, gid, bool(args.get("isRead", True)))
    elif op.op == "flag":
        o365.setMessageFlag(access, gid, bool(args.get("flagged", True)))
    elif op.op == "delete":
        o365.deleteMessage(access, gid, hard=False)          # soft -> Deleted Items
    elif op.op == "move":
        dest = _resolveDestFolder(acct, args.get("destFolder"))
        if not dest:
            raise _ReverseSkip("destination folder not mapped: {!r}".format(args.get("destFolder")))
        o365.moveMessage(access, gid, dest)
    else:
        raise _ReverseSkip("unknown op: " + str(op.op))


def drainReverse():
    """Reverse lane: apply queued HubMail webmail actions (o365_reverse_op) back to O365 via
    Graph. One access token per account; bounded retries; never raises into the daemon loop.
    Reverse writes touch only Graph (never the local store or the ledger), so there is no new
    concurrency with the injector and no echo loop (forward sync skips ledgered messages).
    Returns the number of ops applied."""
    from orm import DB
    from orm.office365 import O365Account, O365ReverseOp
    from orm.users import Users
    from tools import office365 as o365
    if not o365.configured():
        return 0
    acctIDs = [a for (a,) in DB.session.query(O365ReverseOp.accountID)
               .filter(O365ReverseOp.status == "pending").distinct().all()]
    applied = 0
    for aid in acctIDs:
        acct = O365Account.query.filter(O365Account.ID == aid).first()
        if acct is None or acct.status == "disconnected":
            continue
        ops = (O365ReverseOp.query
               .filter(O365ReverseOp.accountID == aid, O365ReverseOp.status == "pending")
               .order_by(O365ReverseOp.ID.asc()).limit(_REVERSE_BATCH).all())
        if not ops:
            continue
        user = Users.query.filter(Users.ID == acct.userID).first()
        app = _appForUser(user) if user else None
        if app is None:
            for op in ops:
                op.attempts += 1
                op.lastError = "domain Office365 app not configured"
                if op.attempts >= _REVERSE_MAX_ATTEMPTS:
                    op.status = "failed"
            DB.session.commit()
            continue
        try:
            access = _accessToken(acct, app)                 # may flip acct->error, raises O365AuthError
        except o365.O365AuthError:
            for op in ops:                                   # keep pending (a reconnect picks them up), but bound
                op.attempts += 1
                op.lastError = "reconnect required (token refresh failed)"
                if op.attempts >= _REVERSE_MAX_ATTEMPTS:
                    op.status = "failed"
            DB.session.commit()
            continue
        for op in ops:
            try:
                _applyReverse(access, acct, op)
                op.status, op.lastError = "done", None
                applied += 1
            except _ReverseSkip as ex:
                op.status, op.lastError = "failed", str(ex)[:250]   # terminal, no retry
            except o365.O365Throttled:
                DB.session.commit()                          # back off; the rest stay pending
                return applied
            except o365.O365AuthError as ex:
                # 401 mid-drain = the access token went stale; stop this account now and retry next
                # tick with a fresh token. (A missing-scope write returns 403 -> O365Error below, which
                # exhausts attempts and marks the op failed: the user must reconnect with Mail.ReadWrite.)
                op.attempts += 1
                op.lastError = "write auth error (stale token / reconnect): " + str(ex)[:180]
                if op.attempts >= _REVERSE_MAX_ATTEMPTS:
                    op.status = "failed"
                DB.session.commit()
                break
            except o365.O365Error as ex:
                op.attempts += 1
                op.lastError = str(ex)[:250]
                if op.attempts >= _REVERSE_MAX_ATTEMPTS:
                    op.status = "failed"
        DB.session.commit()
    if applied:
        logger.info("reverse sync: applied %d op(s)", applied)
    return applied


def daemon(interval=300):
    """Run continuously with two lanes:
      * backstop -- a full delta sweep of every connected account every `interval` seconds
        (catches anything a missed webhook dropped, and creates/renews subscriptions);
      * push -- every _PUSH_POLL seconds, sync just the accounts a Graph change notification
        flagged, so new mail lands within seconds instead of up to `interval`.
    Single-threaded by design: the webhook endpoint only sets the dirty flag, so this process
    is the sole injector and there is never a concurrent mt2exm. (A long first backfill blocks
    the loop until it finishes; that's fine -- push is only needed once caught up.)"""
    logger.info("o365 sync daemon starting (interval=%ss, push-poll=%ss)", interval, _PUSH_POLL)
    last_full = 0.0
    while True:
        try:
            if time.time() - last_full >= interval:
                syncOnce()
                last_full = time.time()
            else:
                syncDirty()
            drainReverse()          # push queued HubMail actions back to O365 (cheap no-op when empty)
        except Exception:
            logger.exception("sync loop crashed")
        time.sleep(max(2, _PUSH_POLL))


def _bootstrap():
    """Minimal standalone bootstrap so the worker can run outside uWSGI."""
    import logging as _l
    _l.basicConfig(level=os.environ.get("O365_LOGLEVEL", "INFO"),
                   format="%(asctime)s %(levelname)s %(name)s %(message)s")
    import tools.config  # noqa: F401  (loads Config)
    import orm  # noqa: F401  (initialises DB)


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="HubMail Office365 sync worker")
    ap.add_argument("--loop", action="store_true", help="run continuously")
    ap.add_argument("--interval", type=int, default=int(os.environ.get("O365_INTERVAL", "300")))
    args = ap.parse_args()
    _bootstrap()
    daemon(args.interval) if args.loop else syncOnce()
