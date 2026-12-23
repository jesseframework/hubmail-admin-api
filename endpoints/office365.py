# -*- coding: utf-8 -*-
# SPDX-License-Identifier: AGPL-3.0-or-later
# SPDX-FileCopyrightText: 2026 Future Edge Technology Inc (HubMail)
"""Office365 (Microsoft Graph) mailbox-sync endpoints.

Regular mailbox users cannot obtain an admin-api JWT (userLoginAllowed gates on an admin
role), so the user-facing flow is driven by the webmail BFF acting as a trusted internal
service -- the same shared-secret model as the existing core-helper (X-Internal-Token) --
naming the acting user. Admins use the JWT routes under /domains/... (for admin-web).

Service bridge (webmail BFF; header X-Internal-Token + X-Act-As: <email> or ?user=):
    GET    /office365/svc/config
    GET    /office365/svc/accounts
    GET    /office365/svc/oauth/start        -> { authorizeURL }  (open in a popup)
    PATCH  /office365/svc/accounts/<id>       syncMode / pause|resume
    DELETE /office365/svc/accounts/<id>       disconnect
Public (Microsoft redirect URI):
    GET    /office365/oauth/callback          exchanges code, stores sealed token
Admin (domain admin, JWT; mirrors the Fetchmail tab):
    GET    /domains/<domainID>/users/<userID>/office365
    DELETE /domains/<domainID>/users/<userID>/office365/<id>
"""

import api
from api.core import API, secure
from api.security import checkPermissions

from flask import request, jsonify, Response

import jwt as jwtlib
from datetime import datetime, timedelta

from tools import office365 as o365
from tools.config import Config
from tools.permissions import DomainAdminROPermission, DomainAdminPermission

_STATE_TTL = timedelta(minutes=10)


# ---- feature gating ---------------------------------------------------------

def _enabledForDomain(domainName):
    """admin enables the feature per domain via config `office365.enabledDomains`
    (a list of domain names, or ['*'] for all). Default when unset: all."""
    if not o365.enabled():
        return False
    allow = (Config.get("office365") or {}).get("enabledDomains")
    if not allow or "*" in allow:
        return True
    return domainName in allow


def _callerDomain(user):
    return user.username.split("@", 1)[1] if "@" in user.username else ""


# ---- OAuth state (signed with the API's existing RSA keypair) ---------------

def _mkState(userID):
    from api.security import jwtPrivkey
    now = datetime.utcnow()
    return jwtlib.encode({"sub": int(userID), "typ": "o365_oauth", "iat": now, "exp": now + _STATE_TTL},
                         jwtPrivkey, "RS256")


def _readState(token):
    from api.security import jwtPubkey
    claims = jwtlib.decode(token, jwtPubkey, algorithms=["RS256"])
    if claims.get("typ") != "o365_oauth":
        raise ValueError("unexpected state token type")
    return int(claims["sub"])


def _tenantFromIdToken(idToken):
    if not idToken:
        return ""
    try:
        return jwtlib.decode(idToken, options={"verify_signature": False}).get("tid", "") or ""
    except Exception:
        return ""


def _popupHTML(ok, message):
    status = "connected" if ok else "error"
    webmail = (Config.get("office365") or {}).get("webmailURL", "")
    body = ("""<!doctype html><meta charset="utf-8"><title>Office365</title>
<body style="font-family:system-ui;padding:2rem;text-align:center">
<p>{msg}</p><p>You can close this window.</p>
<script>try{{if(window.opener){{window.opener.postMessage({{source:"hubmail-o365",status:"{st}"}},"*");}}}}catch(e){{}}
setTimeout(function(){{ {redir} window.close(); }}, 800);</script></body>""").format(
        msg=message, st=status,
        redir=("window.location='%s';" % (webmail + "/#settings=accounts")) if (webmail and not ok) else "")
    return Response(body, mimetype="text/html")


# ---- service bridge (authenticated by the shared internal token) ------------

def _svcUser():
    """Validate an internal service call and return the named acting user, or None."""
    token = (Config.get("office365") or {}).get("internalToken")
    if not token or request.headers.get("X-Internal-Token") != token:
        return None
    email = request.headers.get("X-Act-As") or request.args.get("user")
    if not email:
        return None
    from orm.users import Users
    return Users.query.filter(Users.username == email).first()


@API.route(api.BaseRoute+"/office365/svc/config", methods=["GET"])
@secure(requireDB=True, requireAuth=False)
def o365SvcConfig():
    user = _svcUser()
    if user is None:
        return jsonify(message="unauthorized"), 401
    return jsonify(enabled=_enabledForDomain(_callerDomain(user)), scopes=o365.scopes())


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
    if not _enabledForDomain(_callerDomain(user)):
        return jsonify(message="Office365 sync is not enabled for this domain"), 403
    try:
        url = o365.authorizeURL(_mkState(user.ID), loginHint=user.username)
    except o365.O365NotConfigured as err:
        return jsonify(message=str(err)), 503
    return jsonify(authorizeURL=url)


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


# ---- public: Microsoft redirect URI -----------------------------------------

@API.route(api.BaseRoute+"/office365/oauth/callback", methods=["GET"])
@secure(requireDB=True, requireAuth=False)
def o365OauthCallback():
    from orm import DB
    from orm.office365 import O365Account
    from orm.users import Users
    err = request.args.get("error")
    if err:
        return _popupHTML(False, "Microsoft sign-in was cancelled or denied ({}).".format(
            (request.args.get("error_description") or err)[:200]))
    code, state = request.args.get("code"), request.args.get("state")
    if not code or not state:
        return _popupHTML(False, "Missing authorization response.")
    try:
        userID = _readState(state)
    except Exception:
        return _popupHTML(False, "This sign-in link has expired. Please try connecting again.")
    user = Users.query.filter(Users.ID == userID).first()
    if user is None:
        return _popupHTML(False, "Account not found.")
    try:
        tok = o365.exchangeCode(code)
    except o365.O365Error as ex:
        return _popupHTML(False, "Could not complete sign-in: {}".format(str(ex)[:200]))
    refresh = tok.get("refresh_token")
    if not refresh:
        return _popupHTML(False, "Microsoft did not grant offline access. Ask your IT admin to approve the app.")
    try:
        prof = o365.me(tok["access_token"])
        upn = prof.get("userPrincipalName") or prof.get("mail") or user.username
    except o365.O365Error:
        upn = user.username
    acct = O365Account.query.filter(O365Account.userID == userID, O365Account.upn == upn).first()
    if acct is None:
        acct = O365Account(userID=userID, upn=upn)
        DB.session.add(acct)
    acct.tenantID = _tenantFromIdToken(tok.get("id_token"))
    acct.tokenScope = tok.get("scope", "")
    acct.status = "connected"
    acct.lastError = None
    acct.setRefreshToken(refresh)
    DB.session.commit()
    return _popupHTML(True, "Your Office365 mailbox ({}) is now connected to HubMail.".format(upn))


# ---- admin (domain admin, JWT; for admin-web) -------------------------------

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
