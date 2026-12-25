# -*- coding: utf-8 -*-
# SPDX-License-Identifier: AGPL-3.0-or-later
# SPDX-FileCopyrightText: 2026 Future Edge Technology Inc (HubMail)
"""Microsoft identity (OAuth2) + Graph client for Office365 mailbox sync.

MULTI-TENANT PRODUCT: each customer organization brings its OWN Entra app (set per
HubMail domain in admin-web). So every OAuth call is parameterized by that org's app
credentials (`app` dict: clientID, clientSecret, tenantID, scopes) and runs against the
org's own tenant (single-tenant authority). Only the redirect URI, token key and the
webmail<->admin-api internal token are platform-global.

Global config section `office365`:
    redirectURI   (required; the shared callback on the webmail domain)
    tokenKey      (32-byte AES key for tools.aesgcm)
    internalToken (shared secret for the webmail BFF bridge)
    scopes        (optional default)
    webmailURL    (optional)
Per-domain Entra app creds live in the `o365_domain_config` table (orm.office365).
"""

import os
from urllib.parse import urlencode

import requests

from tools.config import Config

GRAPH = "https://graph.microsoft.com/v1.0"
DEFAULT_SCOPES = "offline_access openid profile email User.Read Mail.Read"
# Reverse sync (writing HubMail changes back to O365) needs read+write. Switching an org to
# these scopes requires the user to RECONNECT (an existing Mail.Read refresh token will not be
# upgraded in place). Per-org scopes live in O365DomainConfig.scopes; this is the suggested value.
REVERSE_SCOPES = "offline_access openid profile email User.Read Mail.ReadWrite"
_TIMEOUT = 45


class O365Error(RuntimeError):
    pass


class O365NotConfigured(O365Error):
    pass


class O365AuthError(O365Error):
    """Token/consent problem -> mark the account 'error' and pause polling it."""
    pass


class O365Throttled(O365Error):
    def __init__(self, retryAfter=30):
        super().__init__("throttled")
        self.retryAfter = retryAfter


def _globalConf():
    """Platform-global settings. The Config section `office365` wins; otherwise fall back to
    env, so the deployment can drive everything from Infisical -> hubmail-secrets -> envFrom
    with no conf.d file (matches tools.aesgcm's O365_TOKEN_KEY fallback)."""
    conf = dict(Config.get("office365") or {})
    envmap = {
        "redirectURI": "O365_REDIRECT_URI",
        "tokenKey": "O365_TOKEN_KEY",
        "internalToken": "O365_INTERNAL_TOKEN",
        "scopes": "O365_SCOPES",
        "webmailURL": "O365_WEBMAIL_URL",
        "notifyURL": "O365_NOTIFY_URL",
    }
    for key, env in envmap.items():
        if not conf.get(key):
            val = os.environ.get(env)
            if val:
                conf[key] = val
    return conf


def configured():
    """Platform-level prerequisite: the shared redirect URI is set. (Per-org readiness is
    O365DomainConfig.ready().)"""
    return bool(_globalConf().get("redirectURI"))


def redirectURI():
    uri = _globalConf().get("redirectURI")
    if not uri:
        raise O365NotConfigured("office365.redirectURI is not configured")
    return uri


# Path the webmail BFF serves the Graph change-notification endpoint at (see server.mjs).
NOTIFY_PATH = "/api/o365/notifications"


def notifyURL():
    """Public HTTPS URL Microsoft Graph calls for change notifications (the push lane).

    Explicit `office365.notifyURL` / O365_NOTIFY_URL wins; otherwise derive it from the
    redirect URI's origin + NOTIFY_PATH -- the BFF serves both on the same webmail host, so no
    extra secret is needed. Graph requires https (localhost excepted, which we never use)."""
    uri = _globalConf().get("notifyURL")
    if not uri:
        from urllib.parse import urlsplit, urlunsplit
        parts = urlsplit(redirectURI())           # raises O365NotConfigured if unset
        uri = urlunsplit((parts.scheme, parts.netloc, NOTIFY_PATH, "", ""))
    if not uri.lower().startswith("https://"):
        raise O365NotConfigured("office365 notifyURL must be https")
    return uri


def authorityFor(tenantID):
    return "https://login.microsoftonline.com/" + (tenantID or "organizations")


def scopesFor(app):
    return (app or {}).get("scopes") or _globalConf().get("scopes") or DEFAULT_SCOPES


def _requireApp(app):
    missing = [k for k in ("clientID", "clientSecret", "tenantID") if not (app or {}).get(k)]
    if missing:
        raise O365NotConfigured("domain Office365 app config missing: " + ", ".join(missing))


def authorizeURL(app, state, loginHint=None):
    """Build the org's authorize URL (single-tenant authority)."""
    _requireApp(app)
    params = {
        "client_id": app["clientID"],
        "response_type": "code",
        "redirect_uri": redirectURI(),
        "response_mode": "query",
        "scope": scopesFor(app),
        "state": state,
        "prompt": "select_account",
    }
    if loginHint:
        params["login_hint"] = loginHint
    return authorityFor(app.get("tenantID")) + "/oauth2/v2.0/authorize?" + urlencode(params)


def _token(app, data):
    _requireApp(app)
    data = dict(data, client_id=app["clientID"], client_secret=app["clientSecret"], redirect_uri=redirectURI())
    r = requests.post(authorityFor(app.get("tenantID")) + "/oauth2/v2.0/token", data=data, timeout=_TIMEOUT)
    body = {}
    try:
        body = r.json()
    except ValueError:
        pass
    if r.status_code >= 400:
        err = body.get("error", "")
        msg = (body.get("error_description") or r.text or "")[:400]
        if err in ("invalid_grant", "interaction_required", "consent_required", "invalid_client", "unauthorized_client"):
            raise O365AuthError(msg)
        raise O365Error("token endpoint {}: {}".format(r.status_code, msg))
    return body


def exchangeCode(app, code):
    return _token(app, {"grant_type": "authorization_code", "code": code, "scope": scopesFor(app)})


def refresh(app, refreshToken):
    return _token(app, {"grant_type": "refresh_token", "refresh_token": refreshToken, "scope": scopesFor(app)})


def testApp(app):
    """Validate an org's app creds via the client-credentials grant (the token endpoint
    accepts/rejects clientID+secret+tenant). Raises O365AuthError on bad creds."""
    _token(app, {"grant_type": "client_credentials", "scope": "https://graph.microsoft.com/.default"})
    return True


# ---- Graph (take an access token; app-independent) --------------------------

def _graph(accessToken, path=None, absolute=None, params=None, raw=False, headers=None):
    url = absolute or (GRAPH + path)
    h = {"Authorization": "Bearer " + accessToken, "Accept": "application/json"}
    if headers:
        h.update(headers)
    r = requests.get(url, headers=h, params=params, timeout=_TIMEOUT)
    if r.status_code == 401:
        raise O365AuthError("graph 401 on " + (path or url))
    if r.status_code in (429, 503):
        raise O365Throttled(int(r.headers.get("Retry-After", "30") or 30))
    if r.status_code >= 400:
        raise O365Error("graph {} on {}: {}".format(r.status_code, path or url, (r.text or "")[:300]))
    return r.content if raw else (r.json() if r.content else {})


def me(accessToken):
    return _graph(accessToken, "/me?$select=userPrincipalName,id,mail,displayName")


def listAllFolders(accessToken):
    out, url = [], GRAPH + "/me/mailFolders/delta?$select=displayName,parentFolderId"
    while url:
        page = _graph(accessToken, absolute=url)
        out.extend(page.get("value", []))
        url = page.get("@odata.nextLink")
        if not url:
            break
    return [f for f in out if "@removed" not in f and f.get("id")]


def iterMessageDelta(accessToken, folderID, deltaLink=None, pageSize=100):
    """Yield (changes, removed, deltaLink) pages for a folder's message delta.

    IMPORTANT: do NOT put `$top` on a message-delta query. Graph treats `$top` on delta as a
    hard CAP on the sync window -- it returns that many items then a `@odata.deltaLink` (a
    'you're caught up' cursor), so a `$top=50` sync of a 100k-message folder imported 50 and
    declared done (proven live 2026-12-24). Page size is set with `Prefer: odata.maxpagesize`
    instead; Graph then pages the WHOLE folder via `@odata.nextLink` before the real end
    deltaLink. The Prefer header is harmless on nextLink/deltaLink follow-ups."""
    hdr = {"Prefer": "odata.maxpagesize={}".format(int(pageSize))}
    url = deltaLink or (GRAPH + "/me/mailFolders/{}/messages/delta"
                        "?$select=id,isRead,internetMessageId".format(folderID))
    while url:
        page = _graph(accessToken, absolute=url, headers=hdr)
        changes, removed = [], []
        for it in page.get("value", []):
            (removed if "@removed" in it else changes).append(it.get("id") if "@removed" in it else it)
        nxt = page.get("@odata.nextLink")
        final = page.get("@odata.deltaLink")
        yield changes, removed, final
        url = nxt


def messageMime(accessToken, messageID):
    return _graph(accessToken, "/me/messages/{}/$value".format(messageID), raw=True)


# ---- reverse sync: write local HubMail changes back to Office365 (HubMail -> Graph) ----
# These need the delegated **Mail.ReadWrite** scope (DEFAULT_SCOPES is read-only). An account
# whose token was consented for Mail.Read only will get a Graph 403 here -> the caller marks the
# reverse op failed; the user must reconnect once the org's Entra app adds Mail.ReadWrite.
#
# Correlation: the idempotency ledger never stored the local<->graph message id link
# (O365Ledger.localMID is always NULL), so reverse ops identify a message by its RFC822
# Message-ID (internetMessageId) -- present in every injected MIME, readable via EWS by the
# webmail BFF, and filterable in Graph. findMessageIDByInternetID() resolves it to the opaque
# Graph message id the write endpoints need.

def findMessageIDByInternetID(accessToken, internetMessageID):
    """Resolve an RFC822 Message-ID (e.g. "<abc@contoso.com>") to the Graph message id, or None.

    Graph stores the header verbatim incl. angle brackets; $filter needs it single-quoted with
    any embedded single quote doubled. Returns the first match (Message-IDs are practically
    unique); None if the message isn't in the O365 mailbox (e.g. it originated in HubMail)."""
    if not internetMessageID:
        return None
    val = "'" + internetMessageID.replace("'", "''") + "'"
    page = _graph(accessToken, "/me/messages",
                  params={"$filter": "internetMessageId eq " + val, "$select": "id", "$top": "1"})
    vals = page.get("value") or []
    return vals[0]["id"] if vals else None


def setMessageRead(accessToken, messageID, isRead):
    """Mark a message read/unread in Office365 (PATCH isRead)."""
    return _graphWrite(accessToken, "PATCH", "/me/messages/" + messageID, {"isRead": bool(isRead)})


def setMessageFlag(accessToken, messageID, flagged):
    """Flag / unflag a message in Office365 (PATCH followupFlag)."""
    status = "flagged" if flagged else "notFlagged"
    return _graphWrite(accessToken, "PATCH", "/me/messages/" + messageID, {"flag": {"flagStatus": status}})


def moveMessage(accessToken, messageID, destinationID):
    """Move a message to another Graph mailFolder. destinationID is a Graph folder id or a
    well-known name ("deleteditems", "archive", "inbox", ...). Returns the moved message (its id
    CHANGES after a move -- callers that keep a mapping must update it)."""
    return _graphWrite(accessToken, "POST", "/me/messages/{}/move".format(messageID),
                       {"destinationId": destinationID})


def deleteMessage(accessToken, messageID, hard=False):
    """Delete a message. Default = soft (move to Deleted Items, recoverable, mirrors a webmail
    trash); hard=True issues a Graph DELETE (irrecoverable)."""
    if hard:
        return _graphWrite(accessToken, "DELETE", "/me/messages/" + messageID)
    return moveMessage(accessToken, messageID, "deleteditems")


# ---- Graph change-notification subscriptions (the "new mail" push lane) ------

SUBSCRIBE_RESOURCE = "me/messages"      # fire for new mail ANYWHERE in the mailbox
SUBSCRIBE_CHANGES = "created"           # v1: new mail only (read-state still flows via delta)
SUB_MAX_MINUTES = 4230                  # Graph hard cap for message resources (~2.9 days)


def _graphWrite(accessToken, method, path, body=None):
    """POST/PATCH/DELETE against Graph (subscriptions). Same error mapping as _graph."""
    h = {"Authorization": "Bearer " + accessToken, "Accept": "application/json"}
    r = requests.request(method, GRAPH + path, headers=h, json=body, timeout=_TIMEOUT)
    if r.status_code == 401:
        raise O365AuthError("graph 401 on " + path)
    if r.status_code in (429, 503):
        raise O365Throttled(int(r.headers.get("Retry-After", "30") or 30))
    if r.status_code >= 400:
        raise O365Error("graph {} {} on {}: {}".format(method, r.status_code, path, (r.text or "")[:300]))
    return r.json() if r.content else {}


def _expiry(minutes):
    from datetime import datetime, timedelta
    mins = max(1, min(int(minutes), SUB_MAX_MINUTES))
    return (datetime.utcnow() + timedelta(minutes=mins)).replace(microsecond=0).isoformat() + "Z"


def createSubscription(accessToken, notifyUrl, clientState, minutes=SUB_MAX_MINUTES,
                       resource=SUBSCRIBE_RESOURCE, changeType=SUBSCRIBE_CHANGES):
    """Create a Graph change-notification subscription for the mailbox. Graph validates
    notifyUrl SYNCHRONOUSLY (the endpoint must echo the validationToken within 10s), so the
    BFF notify endpoint has to be live first; a failure here is retried next sweep. Returns
    {id, expirationDateTime, ...}."""
    body = {
        "changeType": changeType,
        "notificationUrl": notifyUrl,
        "lifecycleNotificationUrl": notifyUrl,
        "resource": resource,
        "expirationDateTime": _expiry(minutes),
        "clientState": clientState,
    }
    return _graphWrite(accessToken, "POST", "/subscriptions", body)


def renewSubscription(accessToken, subscriptionID, minutes=SUB_MAX_MINUTES):
    """Extend a subscription's expiry (PATCH). Returns the updated subscription dict."""
    return _graphWrite(accessToken, "PATCH", "/subscriptions/" + subscriptionID,
                       {"expirationDateTime": _expiry(minutes)})


def deleteSubscription(accessToken, subscriptionID):
    _graphWrite(accessToken, "DELETE", "/subscriptions/" + subscriptionID)
    return True
