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
from tools.DataModel import DataModel, Id, Text, Date
from tools import aesgcm

from sqlalchemy import Column, ForeignKey, func, UniqueConstraint
from sqlalchemy.dialects.mysql import CHAR, ENUM, INTEGER, TEXT, TIMESTAMP, VARBINARY, VARCHAR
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
