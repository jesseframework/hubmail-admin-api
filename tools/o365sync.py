# -*- coding: utf-8 -*-
# SPDX-License-Identifier: AGPL-3.0-or-later
# SPDX-FileCopyrightText: 2026 Future Edge Technology Inc (HubMail)
"""Office365 -> HubMail mailbox sync engine (Phase 1: one-way download).

Per connected account, every pass:
  1. refresh the OAuth access token (rotate + re-seal the refresh token)
  2. enumerate Graph mail folders -> mirror them under an "Office 365" folder (pyexmdb)
  3. per folder, Graph delta -> new/changed message ids not in the ledger
  4. download each message's MIME ($value) -> inject into the mapped local folder
     via `gromox-eml2mt | gromox-mt2exm` (the proven PST-import pipeline)
  5. record ledger + persist delta cursors + lastSyncAt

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
    access = _accessToken(acct, app)                  # may raise O365AuthError
    graphFolders = o365.listAllFolders(access)

    with Service("exmdb") as exmdb:
        client = exmdb.user(user)
        client.accountID = user.ID        # _BoundClient needs this (createFolder domain arg)
        localEID = _mapFolders(exmdb, client, acct, graphFolders)

    total = 0
    for gid, leid in localEID.items():
        frow = O365Folder.query.filter(O365Folder.accountID == acct.ID,
                                       O365Folder.graphFolderID == gid).first()
        delta = frow.deltaLink if frow else None
        finalDelta = None
        for changes, removed, final in o365.iterMessageDelta(access, gid, delta):
            for ch in changes:
                mid = ch["id"]
                h = O365Ledger.hashID(mid)
                if O365Ledger.query.get((acct.ID, h)) is not None:
                    continue
                try:
                    mime = o365.messageMime(access, mid)
                except o365.O365Error as ex:
                    logger.warning("fetch MIME %s failed: %s", mid, ex)
                    continue
                if _inject(user.username, mime, folderValue=_folderBArg(leid), isRead=bool(ch.get("isRead"))):
                    DB.session.add(O365Ledger(accountID=acct.ID, msgHash=h, graphMessageID=mid))
                    total += 1
            if final:
                finalDelta = final
        if finalDelta and frow is not None:
            frow.deltaLink = finalDelta
            frow.lastSyncAt = _now()
        DB.session.commit()

    acct.status = "connected"
    acct.lastError = None
    acct.lastSyncAt = _now()
    DB.session.commit()
    logger.info("synced %s: %d new message(s)", acct.upn, total)
    return total


def _now():
    from datetime import datetime
    return datetime.utcnow()


# --- pass + daemon ----------------------------------------------------------

def syncOnce():
    from orm import DB
    from orm.office365 import O365Account
    from tools import office365 as o365
    if not o365.configured():
        logger.info("office365 not configured; nothing to sync")
        return
    accounts = O365Account.query.filter(O365Account.status == "connected").all()
    logger.info("o365 sync pass: %d connected account(s)", len(accounts))
    for acct in accounts:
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


def daemon(interval=300):
    logger.info("o365 sync daemon starting (interval=%ss)", interval)
    while True:
        try:
            syncOnce()
        except Exception:
            logger.exception("sync pass crashed")
        time.sleep(interval)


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
