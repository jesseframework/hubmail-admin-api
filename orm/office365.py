# -*- coding: utf-8 -*-
# SPDX-License-Identifier: AGPL-3.0-or-later
# SPDX-FileCopyrightText: 2026 Future Edge Technology Inc (HubMail)
"""ORM models for the Office365 (Microsoft Graph) mailbox-sync feature.

A user connects one or more Office365 mailboxes via OAuth2; their mail is pulled
with Graph delta queries and injected into their gromox store. Refresh tokens are
stored AES-256-GCM encrypted (see tools.aesgcm) -- never plaintext, never serialized.
"""

from . import DB
from .users import Users
from tools.DataModel import DataModel, Id, Text, Bool, Date
from tools import aesgcm

from sqlalchemy import Column, ForeignKey, func, UniqueConstraint
from sqlalchemy.dialects.mysql import CHAR, ENUM, INTEGER, TEXT, TIMESTAMP, TINYINT, VARBINARY, VARCHAR
from sqlalchemy.orm import relationship


class O365Account(DataModel, DB.Base):
    __tablename__ = "o365_account"
    __table_args__ = (UniqueConstraint("user_id", "upn", name="uq_o365_account_user_upn"),)

    ID = Column("id", INTEGER(10, unsigned=True), nullable=False, primary_key=True)
    userID = Column("user_id", INTEGER(10, unsigned=True), ForeignKey(Users.ID, ondelete="cascade"), nullable=False)
    upn = Column("upn", VARCHAR(320), nullable=False)
    tenantID = Column("tenant_id", VARCHAR(64), nullable=False, server_default="")
    status = Column("status", ENUM("connected", "error", "paused", "disconnected"),
                    nullable=False, server_default="connected")
    syncMode = Column("sync_mode", ENUM("mirror", "merge"), nullable=False, server_default="mirror")
    # AES-256-GCM sealed refresh token (nonce|ciphertext|tag). NEVER exposed via the API.
    refreshTokenEnc = Column("refresh_token_enc", VARBINARY(4096), nullable=True)
    tokenScope = Column("token_scope", VARCHAR(1024), nullable=False, server_default="")
    # local gromox folder id (hex eid) of the mirror root ("Office 365"); null until first sync
    rootFolderEID = Column("root_folder_eid", VARCHAR(32), nullable=True)
    createdAt = Column("created_at", TIMESTAMP, nullable=False, server_default="current_timestamp()")
    lastSyncAt = Column("last_sync_at", TIMESTAMP, nullable=True)
    lastError = Column("last_error", TEXT, nullable=True)
    # --- push lane (Graph change-notification subscription) --------------------
    # The "new mail" fast lane: a Graph subscription on the mailbox calls the webmail BFF the
    # moment mail arrives; the BFF marks syncRequestedAt and the sync daemon picks it up within
    # seconds (vs the delta-poll backstop). subscriptionState is a per-account random secret we
    # set as the subscription's clientState and verify on every notification. None of these are
    # exposed via the API (not in _dictmapping_).
    subscriptionID = Column("subscription_id", VARCHAR(128), nullable=True)
    subscriptionExpiry = Column("subscription_expiry", TIMESTAMP, nullable=True)
    subscriptionState = Column("subscription_state", VARCHAR(64), nullable=True)
    syncRequestedAt = Column("sync_requested_at", TIMESTAMP, nullable=True)

    user = relationship(Users)
    folders = relationship("O365Folder", cascade="all, delete-orphan", backref="account")

    _dictmapping_ = ((Id(), Text("upn"),
                      Text("tenantID"),
                      Text("status", flags="patch"),
                      Text("syncMode", flags="patch"),
                      Date("createdAt", time=True),
                      Date("lastSyncAt", time=True),
                      Text("lastError")),
                     (Id("userID", flags="hidden"),))

    def setRefreshToken(self, token):
        """Seal and store a refresh token. Pass None to clear."""
        self.refreshTokenEnc = aesgcm.seal(token) if token else None

    def getRefreshToken(self):
        """Return the plaintext refresh token, or None."""
        return aesgcm.unseal(self.refreshTokenEnc) if self.refreshTokenEnc else None


class O365Folder(DataModel, DB.Base):
    __tablename__ = "o365_folder"
    __table_args__ = (UniqueConstraint("account_id", "graph_folder_id", name="uq_o365_folder_acct_gid"),)

    ID = Column("id", INTEGER(10, unsigned=True), nullable=False, primary_key=True)
    accountID = Column("account_id", INTEGER(10, unsigned=True),
                       ForeignKey(O365Account.ID, ondelete="cascade"), nullable=False)
    graphFolderID = Column("graph_folder_id", VARCHAR(512), nullable=False)
    localFolderEID = Column("local_folder_eid", VARCHAR(32), nullable=True)
    displayName = Column("display_name", VARCHAR(255), nullable=False, server_default="")
    deltaLink = Column("delta_link", TEXT, nullable=True)
    lastSyncAt = Column("last_sync_at", TIMESTAMP, nullable=True)

    _dictmapping_ = ((Id(), Text("graphFolderID"),
                      Text("displayName"),
                      Date("lastSyncAt", time=True)),
                     (Id("accountID", flags="hidden"),))


class O365Ledger(DB.Base):
    """Idempotency ledger: which Graph message ids have already been injected, so an
    overlapping delta window never re-injects (mt2exm is non-idempotent -> dupes).

    Graph message ids are long/opaque, so the PK is a fixed-length sha256 of the id
    (see hashID); the full id is kept for reference."""
    __tablename__ = "o365_ledger"

    accountID = Column("account_id", INTEGER(10, unsigned=True),
                       ForeignKey(O365Account.ID, ondelete="cascade"), primary_key=True)
    msgHash = Column("msg_hash", CHAR(64), primary_key=True)
    graphMessageID = Column("graph_message_id", VARCHAR(512), nullable=False)
    localMID = Column("local_mid", VARCHAR(64), nullable=True)
    syncedAt = Column("synced_at", TIMESTAMP, nullable=False, server_default="current_timestamp()")

    @staticmethod
    def hashID(graphMessageID):
        import hashlib
        return hashlib.sha256(graphMessageID.encode("utf-8")).hexdigest()


class O365ReverseOp(DB.Base):
    """Reverse-sync queue: a user's action in HubMail webmail (mark read, flag, trash, move)
    that must be written back to their Office365 mailbox via Graph.

    The webmail BFF enqueues one row per action (fast, fire-and-forget); the sync daemon drains
    pending rows -- resolving the message by its RFC822 internetMessageId (the ledger has no
    local<->graph id link) and applying the Graph write. Kept as a plain DB.Base (internal, never
    serialized), so a kwargs constructor is fine (unlike the DataModel subclasses)."""
    __tablename__ = "o365_reverse_op"

    ID = Column("id", INTEGER(10, unsigned=True), nullable=False, primary_key=True)
    accountID = Column("account_id", INTEGER(10, unsigned=True),
                       ForeignKey(O365Account.ID, ondelete="cascade"), nullable=False)
    internetMessageID = Column("internet_message_id", VARCHAR(512), nullable=False, server_default="")
    op = Column("op", ENUM("read", "flag", "delete", "move"), nullable=False)
    args = Column("args", TEXT, nullable=True)                 # JSON blob, op-specific
    status = Column("status", ENUM("pending", "done", "failed"), nullable=False,
                    server_default="pending")
    attempts = Column("attempts", INTEGER(10, unsigned=True), nullable=False, server_default="0")
    lastError = Column("last_error", TEXT, nullable=True)
    createdAt = Column("created_at", TIMESTAMP, nullable=False, server_default="current_timestamp()")
    updatedAt = Column("updated_at", TIMESTAMP, nullable=False, server_default="current_timestamp()",
                       onupdate=func.current_timestamp())


class O365DomainConfig(DataModel, DB.Base):
    """Per-organization (per-HubMail-domain) BYO Entra app. The org's domain admin enters
    their own clientID/clientSecret/tenantID in admin-web; each org's O365 sync runs against
    their own single-tenant Entra app. The client secret is AES-GCM encrypted and never
    returned by the API (only `hasSecret`)."""
    __tablename__ = "o365_domain_config"

    domainID = Column("domain_id", INTEGER(10, unsigned=True),
                      ForeignKey("domains.id", ondelete="cascade"), primary_key=True)
    clientID = Column("client_id", VARCHAR(64), nullable=False, server_default="")
    clientSecretEnc = Column("client_secret_enc", VARBINARY(4096), nullable=True)
    tenantID = Column("tenant_id", VARCHAR(64), nullable=False, server_default="")
    scopes = Column("scopes", VARCHAR(1024), nullable=False, server_default="")
    enabled = Column("enabled", TINYINT(1, unsigned=True), nullable=False, server_default="0")
    updatedAt = Column("updated_at", TIMESTAMP, nullable=False, server_default="current_timestamp()",
                       onupdate=func.current_timestamp())

    _dictmapping_ = ((Id("domainID"), Text("clientID", flags="patch"),
                      Text("tenantID", flags="patch"),
                      Text("scopes", flags="patch"),
                      Bool("enabled", flags="patch"),
                      Date("updatedAt", time=True)),)

    def setClientSecret(self, secret):
        self.clientSecretEnc = aesgcm.seal(secret) if secret else None

    def getClientSecret(self):
        return aesgcm.unseal(self.clientSecretEnc) if self.clientSecretEnc else None

    @property
    def hasSecret(self):
        return self.clientSecretEnc is not None

    def ready(self):
        return bool(self.enabled and self.clientID and self.clientSecretEnc is not None and self.tenantID)
