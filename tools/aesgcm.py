# -*- coding: utf-8 -*-
# SPDX-License-Identifier: AGPL-3.0-or-later
# SPDX-FileCopyrightText: 2026 Future Edge Technology Inc (HubMail)
"""AES-256-GCM sealing for secrets at rest (Office365 OAuth refresh tokens).

The 32-byte key comes from config `office365.tokenKey` (hex or base64), sourced from
Infisical (`/hubmail-o365` -> O365_TOKEN_KEY) in the deployment. Sealed blob layout is
`nonce(12) | ciphertext | tag(16)`. Deliberately NOT the fetchmail plaintext precedent.
"""

import base64
import os

from cryptography.hazmat.primitives.ciphers.aead import AESGCM

from tools.config import Config

_NONCE = 12


def _key():
    conf = Config.get("office365") or {}
    raw = conf.get("tokenKey") or os.environ.get("O365_TOKEN_KEY")
    if not raw:
        raise RuntimeError("office365.tokenKey (32-byte AES key) is not configured")
    raw = raw.strip()
    key = None
    try:
        if len(raw) == 64:
            key = bytes.fromhex(raw)
    except ValueError:
        key = None
    if key is None:
        try:
            key = base64.b64decode(raw, validate=True)
        except Exception:
            key = raw.encode("utf-8")
    if len(key) != 32:
        raise RuntimeError("office365.tokenKey must decode to exactly 32 bytes (got {})".format(len(key)))
    return key


def seal(plaintext):
    """Encrypt a str/bytes secret, returning the sealed blob (bytes)."""
    if isinstance(plaintext, str):
        plaintext = plaintext.encode("utf-8")
    nonce = os.urandom(_NONCE)
    ct = AESGCM(_key()).encrypt(nonce, plaintext, None)
    return nonce + ct


def unseal(blob):
    """Decrypt a sealed blob back to a str. Returns None for empty input."""
    if not blob:
        return None
    blob = bytes(blob)
    nonce, ct = blob[:_NONCE], blob[_NONCE:]
    return AESGCM(_key()).decrypt(nonce, ct, None).decode("utf-8")
