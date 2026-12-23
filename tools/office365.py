# -*- coding: utf-8 -*-
# SPDX-License-Identifier: AGPL-3.0-or-later
# SPDX-FileCopyrightText: 2026 Future Edge Technology Inc (HubMail)
"""Microsoft identity (OAuth2) + Graph client for Office365 mailbox sync.

Config section `office365`:
    clientID, clientSecret, redirectURI  (required)
    authority   (default https://login.microsoftonline.com/common)
    scopes      (default below)
    tokenKey    (32-byte AES key for tools.aesgcm; required to store tokens)
All sourced from Infisical (/hubmail-o365) in the deployment.
"""

from urllib.parse import urlencode

import requests

from tools.config import Config

GRAPH = "https://graph.microsoft.com/v1.0"
DEFAULT_AUTHORITY = "https://login.microsoftonline.com/common"
DEFAULT_SCOPES = "offline_access openid profile email User.Read Mail.Read"
_TIMEOUT = 45


class O365Error(RuntimeError):
    pass


class O365NotConfigured(O365Error):
    pass


class O365AuthError(O365Error):
    """Token/consent problem -> the account should be marked 'error' and polling paused."""
    pass


class O365Throttled(O365Error):
    def __init__(self, retryAfter=30):
        super().__init__("throttled")
        self.retryAfter = retryAfter


def _conf():
    c = Config.get("office365") or {}
    missing = [k for k in ("clientID", "clientSecret", "redirectURI") if not c.get(k)]
    if missing:
        raise O365NotConfigured("office365 config missing: " + ", ".join(missing))
    return c


def enabled():
    c = Config.get("office365") or {}
    return bool(c.get("clientID") and c.get("clientSecret") and c.get("redirectURI"))


def _authority(c):
    return (c.get("authority") or DEFAULT_AUTHORITY).rstrip("/")


def scopes():
    return (Config.get("office365") or {}).get("scopes") or DEFAULT_SCOPES


def authorizeURL(state, loginHint=None):
    c = _conf()
    params = {
        "client_id": c["clientID"],
        "response_type": "code",
        "redirect_uri": c["redirectURI"],
        "response_mode": "query",
        "scope": scopes(),
        "state": state,
        "prompt": "select_account",
    }
    if loginHint:
        params["login_hint"] = loginHint
    return _authority(c) + "/oauth2/v2.0/authorize?" + urlencode(params)


def _token(data):
    c = _conf()
    data = dict(data, client_id=c["clientID"], client_secret=c["clientSecret"], redirect_uri=c["redirectURI"])
    r = requests.post(_authority(c) + "/oauth2/v2.0/token", data=data, timeout=_TIMEOUT)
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


def exchangeCode(code):
    """Authorization-code -> token set. Returns the raw token response dict."""
    return _token({"grant_type": "authorization_code", "code": code, "scope": scopes()})


def refresh(refreshToken):
    """Refresh-token grant. Returns the raw token response dict (may include a rotated refresh_token)."""
    return _token({"grant_type": "refresh_token", "refresh_token": refreshToken, "scope": scopes()})


def _graph(accessToken, path=None, absolute=None, params=None, raw=False):
    url = absolute or (GRAPH + path)
    r = requests.get(url, headers={"Authorization": "Bearer " + accessToken,
                                   "Accept": "application/json"},
                     params=params, timeout=_TIMEOUT)
    if r.status_code == 401:
        raise O365AuthError("graph 401 on " + (path or url))
    if r.status_code == 429 or r.status_code == 503:
        raise O365Throttled(int(r.headers.get("Retry-After", "30") or 30))
    if r.status_code >= 400:
        raise O365Error("graph {} on {}: {}".format(r.status_code, path or url, (r.text or "")[:300]))
    return r.content if raw else (r.json() if r.content else {})


def me(accessToken):
    return _graph(accessToken, "/me?$select=userPrincipalName,id,mail,displayName")


def listAllFolders(accessToken):
    """Flat list of every mail folder (incl. nested): {id, displayName, parentFolderId}."""
    out, url = [], GRAPH + "/me/mailFolders/delta?$select=displayName,parentFolderId"
    while url:
        page = _graph(accessToken, absolute=url)
        out.extend(page.get("value", []))
        url = page.get("@odata.nextLink")  # deltaLink ends enumeration (no nextLink)
        if not url:
            break
    # drop tombstones from the delta feed
    return [f for f in out if "@removed" not in f and f.get("id")]


def iterMessageDelta(accessToken, folderID, deltaLink=None):
    """Yield (changes, removedIDs, finalDeltaLink). finalDeltaLink is set only on the last page.

    `changes` items are {id, isRead, internetMessageId}. Resume by passing the stored deltaLink."""
    if deltaLink:
        url = deltaLink
    else:
        url = (GRAPH + "/me/mailFolders/{}/messages/delta"
               "?$select=id,isRead,internetMessageId&$top=50".format(folderID))
    while url:
        page = _graph(accessToken, absolute=url)
        changes, removed = [], []
        for it in page.get("value", []):
            if "@removed" in it:
                removed.append(it.get("id"))
            else:
                changes.append(it)
        nxt = page.get("@odata.nextLink")
        final = page.get("@odata.deltaLink")
        yield changes, removed, final
        url = nxt


def messageMime(accessToken, messageID):
    """Raw RFC822 MIME bytes for a message (Graph $value)."""
    return _graph(accessToken, "/me/messages/{}/$value".format(messageID), raw=True)
