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

INTEGRATION POINTS still to confirm against the DEPLOYED gromox binaries (probe like we
did for `gromox-mbop` during the PST import — source is a blobless clone here):
  * mt2exm per-message folder targeting + read/unread flag (see _inject).
  * the worker image must carry BOTH the admin-api Python (ORM/pyexmdb) AND the gromox
    tools (eml2mt/mt2exm), and reach exmdb. (Deployment/packaging decision.)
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


# --- token ------------------------------------------------------------------

def _accessToken(acct):
    """Refresh and return an access token for the account; rotate the stored refresh
    token. On an auth/consent failure, mark the account 'error' and re-raise."""
    from orm import DB
    from tools import office365 as o365
    rt = acct.getRefreshToken()
    if not rt:
        raise o365.O365AuthError("no stored refresh token")
    try:
        tok = o365.refresh(rt)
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
    # type 1 == FOLDER_GENERIC (mail); see cli/exmdb folderCreate
    eid = client.createFolder(client.accountID, name, 1, "", parentEID)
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
            row = O365Folder(accountID=acct.ID, graphFolderID=gid)
            DB.session.add(row)
        row.displayName = f.get("displayName") or ""
        row.localFolderEID = str(eid)
        return eid

    for gid in byGraphID:
        resolve(gid)
    DB.session.commit()
    return localEID


# --- message injection (gromox-eml2mt | gromox-mt2exm) ----------------------

def _inject(username, mime, targetFolderEID=None, isRead=False):
    """Inject one RFC822 message into the user's store. Returns True on success.

    INTEGRATION POINT: confirm mt2exm's per-folder target + read-flag options against the
    deployed binary. Until then this delivers to the store's default (Inbox); folder
    mirroring uses the EIDs from _mapFolders once the mt2exm target flag is wired."""
    try:
        p1 = subprocess.Popen([EML2MT], stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                              stderr=subprocess.PIPE)
        mt2exm_cmd = [MT2EXM, "-u", username]
        # TODO(integration): add mt2exm target-folder (targetFolderEID) + read flag once
        # confirmed on the live binary (probe `gromox-mt2exm --help`).
        p2 = subprocess.Popen(mt2exm_cmd, stdin=p1.stdout, stdout=subprocess.PIPE,
                              stderr=subprocess.PIPE)
        p1.stdout.close()
        p1.stdin.write(mime if isinstance(mime, (bytes, bytearray)) else mime.encode())
        p1.stdin.close()
        err2 = p2.communicate(timeout=120)[1]
        p1.wait(timeout=120)
        if p2.returncode != 0:
            logger.warning("mt2exm failed for %s: %s", username, (err2 or b"")[:200])
            return False
        return True
    except Exception as ex:
        logger.warning("inject failed for %s: %s", username, ex)
        return False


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
    access = _accessToken(acct)                       # may raise O365AuthError
    graphFolders = o365.listAllFolders(access)

    with Service("exmdb") as exmdb:
        client = exmdb.user(user)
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
                if _inject(user.username, mime, targetFolderEID=leid, isRead=ch.get("isRead")):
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
    if not o365.enabled():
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
