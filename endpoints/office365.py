# -*- coding: utf-8 -*-
# SPDX-License-Identifier: AGPL-3.0-or-later
# SPDX-FileCopyrightText: 2026 Future Edge Technology Inc (HubMail)
"""Office365 (Microsoft Graph) mailbox-sync endpoints — multi-tenant (BYO Entra app).

Each customer org's domain admin sets their OWN Entra app (clientID/secret/tenantID) for
their HubMail domain; every OAuth call resolves the acting user's domain -> that domain's
app. The redirect URI is a single shared callback on the WEBMAIL domain; the webmail BFF
receives Microsoft's redirect and POSTs code+state to the /exchange service endpoint here
(so the client secret stays in admin-api).

Admin (domain admin, JWT; for admin-web):
    GET/PUT /domains/<d>/office365/config          the org's Entra app (secret write-only)
    POST    /domains/<d>/office365/config/test      validate the creds
    GET     /domains/<d>/users/<u>/office365         a user's connected accounts
    DELETE  /domains/<d>/users/<u>/office365/<id>    force-disconnect
Service bridge (webmail BFF; X-Internal-Token [+ X-Act-As: <email>]):
    GET    /office365/svc/config
    GET    /office365/svc/accounts
    GET    /office365/svc/oauth/start               -> { authorizeURL }
    POST   /office365/svc/oauth/exchange            { code, state } -> stores token
    PATCH  /office365/svc/accounts/<id>
    DELETE /office365/svc/accounts/<id>
"""

import api
from api.core import API, secure
from api.security import checkPermissions

from flask import request, jsonify

import jwt as jwtlib
from datetime import datetime, timedelta

from tools import office365 as o365
from tools.config import Config
from tools.permissions import DomainAdminROPermission, DomainAdminPermission

_STATE_TTL = timedelta(minutes=10)


# ---- per-domain app resolution ----------------------------------------------

def _cfgRow(domainID, create=False):
    from orm import DB
    from orm.office365 import O365DomainConfig
    cfg = O365DomainConfig.query.filter(O365DomainConfig.domainID == domainID).first()
    if cfg is None and create:
        cfg = O365DomainConfig({})
        cfg.domainID = domainID
        DB.session.add(cfg)
    return cfg


def _appFromRow(cfg):
    if cfg is None:
        return None
    return {"clientID": cfg.clientID, "clientSecret": cfg.getClientSecret(),
            "tenantID": cfg.tenantID, "scopes": cfg.scopes or None}


def _appForDomain(domainID):
    """The ready app for a domain, or None if not configured/enabled."""
    cfg = _cfgRow(domainID)
    if cfg is None or not cfg.ready():
        return None
    return _appFromRow(cfg)


def _cfgView(cfg, domainID):
    if cfg is None:
        return {"domainID": domainID, "clientID": "", "tenantID": "", "scopes": "",
                "enabled": False, "hasSecret": False, "ready": False}
    return {"domainID": domainID, "clientID": cfg.clientID or "", "tenantID": cfg.tenantID or "",
            "scopes": cfg.scopes or "", "enabled": bool(cfg.enabled), "hasSecret": cfg.hasSecret,
            "ready": cfg.ready()}


# ---- OAuth state (signed with the API's existing RSA keypair) ---------------

def _mkState(userID):
    from api.security import jwtPrivkey
    now = datetime.utcnow()
    # PyJWT >= 2.10 enforces RFC 7519: "sub" MUST be a string, else decode() raises
    # InvalidSubjectError. _readState() casts it back to int.
    return jwtlib.encode({"sub": str(int(userID)), "typ": "o365_oauth", "iat": now, "exp": now + _STATE_TTL},
                         jwtPrivkey, "RS256")


def _readState(token):
    from api.security import jwtPubkey
    claims = jwtlib.decode(token, jwtPubkey, algorithms=["RS256"])
    if claims.get("typ") != "o365_oauth":
        raise ValueError("unexpected state token type")
    return int(claims["sub"])


# ---- service-bridge auth (shared internal token) ----------------------------

def _internalOK():
    token = o365._globalConf().get("internalToken")
    return bool(token) and request.headers.get("X-Internal-Token") == token


def _svcUser():
    if not _internalOK():
        return None
    email = request.headers.get("X-Act-As") or request.args.get("user")
    if not email:
        return None
    from orm.users import Users
    return Users.query.filter(Users.username == email).first()


def _upsertAccount(user, tok):
    """Store/refresh the connected account from a token response. Returns (upn, error)."""
    from orm import DB
    from orm.office365 import O365Account
    refresh = tok.get("refresh_token")
    if not refresh:
        return None, "Microsoft did not grant offline access. Ask your IT admin to approve the app."
    try:
        prof = o365.me(tok["access_token"])
        upn = prof.get("userPrincipalName") or prof.get("mail") or user.username
    except o365.O365Error:
        upn = user.username
    acct = O365Account.query.filter(O365Account.userID == user.ID, O365Account.upn == upn).first()
    if acct is None:
        acct = O365Account({})
        acct.userID = user.ID
        acct.upn = upn
        DB.session.add(acct)
    acct.tenantID = tok.get("tid") or acct.tenantID or ""
    acct.tokenScope = tok.get("scope", "")
    acct.status = "connected"
    acct.lastError = None
    acct.setRefreshToken(refresh)
    DB.session.commit()
    return upn, None


# ---- admin (domain admin, JWT) — the org's Entra app config -----------------

@API.route(api.BaseRoute+"/domains/<int:domainID>/office365/config", methods=["GET", "PUT"])
@secure(requireDB=True, authLevel="user")
def o365DomainConfig(domainID):
    from orm import DB
    if request.method == "GET":
        checkPermissions(DomainAdminROPermission(domainID))
        return jsonify(_cfgView(_cfgRow(domainID), domainID))
    checkPermissions(DomainAdminPermission(domainID))
    data = request.get_json(silent=True) or {}
    cfg = _cfgRow(domainID, create=True)
    if "clientID" in data:
        cfg.clientID = (data.get("clientID") or "").strip()
    if "tenantID" in data:
        cfg.tenantID = (data.get("tenantID") or "").strip()
    if "scopes" in data:
        cfg.scopes = (data.get("scopes") or "").strip()
    if "enabled" in data:
        cfg.enabled = 1 if data.get("enabled") else 0
    if data.get("clientSecret"):                      # write-only; empty/absent keeps the stored one
        cfg.setClientSecret(data["clientSecret"].strip())
    DB.session.commit()
    return jsonify(_cfgView(cfg, domainID))


@API.route(api.BaseRoute+"/domains/<int:domainID>/office365/config/test", methods=["POST"])
@secure(requireDB=True, authLevel="user")
def o365DomainConfigTest(domainID):
    checkPermissions(DomainAdminPermission(domainID))
    app = _appFromRow(_cfgRow(domainID))
    if not app or not (app.get("clientID") and app.get("clientSecret") and app.get("tenantID")):
        return jsonify(ok=False, message="Enter clientID, clientSecret and tenantID first."), 200
    if not o365.configured():
        return jsonify(ok=False, message="Platform redirect URI is not configured."), 200
    try:
        o365.testApp(app)
        return jsonify(ok=True, message="Credentials accepted by Microsoft.")
    except o365.O365AuthError as ex:
        return jsonify(ok=False, message="Rejected by Microsoft: " + str(ex)[:200]), 200
    except o365.O365Error as ex:
        return jsonify(ok=False, message=str(ex)[:200]), 200


@API.route(api.BaseRoute+"/domains/<int:domainID>/users/<int:userID>/office365", methods=["GET"])
@secure(requireDB=True)
def o365AdminList(domainID, userID):
    checkPermissions(DomainAdminROPermission(domainID))
    from orm.office365 import O365Account
    accts = O365Account.query.filter(O365Account.userID == userID).all()
    return jsonify(data=[a.fulldesc() for a in accts])


@API.route(api.BaseRoute+"/domains/<int:domainID>/users/<int:userID>/office365/<int:accountID>", methods=["DELETE"])
@secure(requireDB=True)
def o365AdminDelete(domainID, userID, accountID):
    checkPermissions(DomainAdminPermission(domainID))
    from orm import DB
    from orm.office365 import O365Account
    acct = O365Account.query.filter(O365Account.ID == accountID, O365Account.userID == userID).first()
    if acct is None:
        return jsonify(message="Account not found"), 404
    DB.session.delete(acct)
    DB.session.commit()
    return jsonify(message="disconnected"), 200


# ---- service bridge (webmail BFF) -------------------------------------------

@API.route(api.BaseRoute+"/office365/svc/config", methods=["GET"])
@secure(requireDB=True, requireAuth=False)
def o365SvcConfig():
    user = _svcUser()
    if user is None:
        return jsonify(message="unauthorized"), 401
    enabled = o365.configured() and _appForDomain(user.domainID) is not None
    return jsonify(enabled=enabled)


@API.route(api.BaseRoute+"/office365/svc/accounts", methods=["GET"])
@secure(requireDB=True, requireAuth=False)
def o365SvcList():
    user = _svcUser()
    if user is None:
        return jsonify(message="unauthorized"), 401
    from orm.office365 import O365Account
    accts = O365Account.query.filter(O365Account.userID == user.ID).all()
    return jsonify(data=[a.fulldesc() for a in accts])


@API.route(api.BaseRoute+"/office365/svc/oauth/start", methods=["GET"])
@secure(requireDB=True, requireAuth=False)
def o365SvcStart():
    user = _svcUser()
    if user is None:
        return jsonify(message="unauthorized"), 401
    app = _appForDomain(user.domainID)
    if app is None:
        return jsonify(message="Office365 sync is not set up for this domain"), 403
    try:
        url = o365.authorizeURL(app, _mkState(user.ID), loginHint=user.username)
    except o365.O365NotConfigured as err:
        return jsonify(message=str(err)), 503
    return jsonify(authorizeURL=url)


@API.route(api.BaseRoute+"/office365/svc/oauth/exchange", methods=["POST"])
@secure(requireDB=True, requireAuth=False)
def o365SvcExchange():
    if not _internalOK():
        return jsonify(ok=False, message="unauthorized"), 401
    data = request.get_json(silent=True) or {}
    code, state = data.get("code"), data.get("state")
    if not code or not state:
        return jsonify(ok=False, message="Missing authorization response."), 200
    try:
        userID = _readState(state)
    except Exception:
        return jsonify(ok=False, message="This sign-in link has expired. Please try again."), 200
    from orm.users import Users
    user = Users.query.filter(Users.ID == userID).first()
    if user is None:
        return jsonify(ok=False, message="Account not found."), 200
    app = _appForDomain(user.domainID)
    if app is None:
        return jsonify(ok=False, message="Office365 sync is not set up for this domain."), 200
    try:
        tok = o365.exchangeCode(app, code)
    except o365.O365Error as ex:
        return jsonify(ok=False, message="Could not complete sign-in: " + str(ex)[:200]), 200
    upn, err = _upsertAccount(user, tok)
    if err:
        return jsonify(ok=False, message=err), 200
    return jsonify(ok=True, upn=upn)


@API.route(api.BaseRoute+"/office365/svc/accounts/<int:accountID>", methods=["PATCH", "DELETE"])
@secure(requireDB=True, requireAuth=False)
def o365SvcAccount(accountID):
    user = _svcUser()
    if user is None:
        return jsonify(message="unauthorized"), 401
    from orm import DB
    from orm.office365 import O365Account
    acct = O365Account.query.filter(O365Account.ID == accountID, O365Account.userID == user.ID).first()
    if acct is None:
        return jsonify(message="Account not found"), 404
    if request.method == "DELETE":
        DB.session.delete(acct)
        DB.session.commit()
        return jsonify(message="disconnected"), 200
    data = request.get_json(silent=True) or {}
    if data.get("syncMode") in ("mirror", "merge"):
        acct.syncMode = data["syncMode"]
    if data.get("status") in ("paused", "connected"):
        acct.status = data["status"]
        if acct.status == "connected":
            acct.lastError = None
    DB.session.commit()
    return jsonify(acct.fulldesc())


@API.route(api.BaseRoute+"/office365/svc/notify", methods=["POST"])
@secure(requireDB=True, requireAuth=False)
def o365SvcNotify():
    """Graph change-notification sink (the push lane). The webmail BFF validates nothing and
    just forwards Microsoft's batch here (it has already 202'd Graph); we map each entry's
    subscriptionId -> account, verify the clientState we set at subscribe time, and flag the
    account for an immediate sync. Keyed by subscriptionId, so no X-Act-As -- just the shared
    internal token. Returns fast (the daemon does the actual work)."""
    if not _internalOK():
        return jsonify(ok=False, message="unauthorized"), 401
    from orm import DB
    from orm.office365 import O365Account
    data = request.get_json(silent=True) or {}
    marked = 0
    for it in (data.get("value") or []):
        sid = it.get("subscriptionId")
        if not sid:
            continue
        acct = O365Account.query.filter(O365Account.subscriptionID == sid).first()
        if acct is None:
            continue
        # Reject spoofed/stale notifications: clientState must match what we stored at subscribe.
        if acct.subscriptionState and it.get("clientState") != acct.subscriptionState:
            continue
        life = it.get("lifecycleEvent")
        if life == "subscriptionRemoved":
            acct.subscriptionID = None            # recreate on the next sweep
            acct.subscriptionExpiry = None
        # notification (no lifecycleEvent) or missed/reauthorizationRequired -> resync; the
        # next pass also renews/recreates the subscription and refreshes the token.
        acct.syncRequestedAt = datetime.utcnow()
        marked += 1
    DB.session.commit()
    return jsonify(ok=True, marked=marked)


@API.route(api.BaseRoute+"/office365/svc/reverse", methods=["POST"])
@secure(requireDB=True, requireAuth=False)
def o365SvcReverse():
    """Reverse lane: the webmail BFF enqueues a user action (mark read/flag/trash/move) to be
    written back to the user's O365 mailbox. Fire-and-forget -- we only queue it (the sync
    daemon drains o365_reverse_op) and return at once. Correlation is by RFC822
    internetMessageId (the ledger stores no local<->graph id link). One row per non-disconnected
    account of the acting user (usually exactly one); the drain resolves the message per mailbox
    and skips any account that doesn't hold it.

    Always returns HTTP 200 with an `ok` flag (like svc/oauth/exchange) -- the shipped
    openapi.yaml declares only 200 for the svc ops, so a 401/202 would fail response validation
    and surface as 500."""
    import json as _json
    from orm import DB
    from orm.office365 import O365Account, O365ReverseOp
    user = _svcUser()
    if user is None:
        return jsonify(ok=False, message="unauthorized"), 200
    data = request.get_json(silent=True) or {}
    imid = (data.get("internetMessageId") or "").strip()
    op = data.get("op")
    if not imid or op not in ("read", "flag", "delete", "move"):
        return jsonify(ok=False, message="bad request"), 200
    args = data.get("args")
    if not isinstance(args, dict):
        args = {}
    accts = O365Account.query.filter(O365Account.userID == user.ID,
                                     O365Account.status != "disconnected").all()
    queued = 0
    for acct in accts:
        DB.session.add(O365ReverseOp(accountID=acct.ID, internetMessageID=imid[:512],
                                     op=op, args=_json.dumps(args), status="pending"))
        queued += 1
    DB.session.commit()
    return jsonify(ok=True, queued=queued)
