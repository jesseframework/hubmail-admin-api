-- SPDX-License-Identifier: AGPL-3.0-or-later
-- SPDX-FileCopyrightText: 2026 Future Edge Technology Inc (HubMail)
-- Office365 (Microsoft Graph) mailbox-sync tables.
-- Applied out-of-band at deploy (grommunio ships schema via gromox-dbop; this is a
-- HubMail add-on, so it is applied as an idempotent migration against the admin DB).

-- Per-organization BYO Entra app config (the org's domain admin enters these in admin-web).
CREATE TABLE IF NOT EXISTS `o365_domain_config` (
  `domain_id`         INT(10) UNSIGNED NOT NULL,
  `client_id`         VARCHAR(64) NOT NULL DEFAULT '',
  `client_secret_enc` VARBINARY(4096) DEFAULT NULL,   -- AES-256-GCM
  `tenant_id`         VARCHAR(64) NOT NULL DEFAULT '',
  `scopes`            VARCHAR(1024) NOT NULL DEFAULT '',
  `enabled`           TINYINT(1) UNSIGNED NOT NULL DEFAULT 0,
  `updated_at`        TIMESTAMP NOT NULL DEFAULT current_timestamp() ON UPDATE current_timestamp(),
  PRIMARY KEY (`domain_id`),
  CONSTRAINT `fk_o365_domcfg_domain` FOREIGN KEY (`domain_id`) REFERENCES `domains` (`id`) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS `o365_account` (
  `id`                INT(10) UNSIGNED NOT NULL AUTO_INCREMENT,
  `user_id`           INT(10) UNSIGNED NOT NULL,
  `upn`               VARCHAR(320) NOT NULL,
  `tenant_id`         VARCHAR(64) NOT NULL DEFAULT '',
  `status`            ENUM('connected','error','paused','disconnected') NOT NULL DEFAULT 'connected',
  `sync_mode`         ENUM('mirror','merge') NOT NULL DEFAULT 'mirror',
  `refresh_token_enc` VARBINARY(4096) DEFAULT NULL,
  `token_scope`       VARCHAR(1024) NOT NULL DEFAULT '',
  `root_folder_eid`   VARCHAR(32) DEFAULT NULL,
  `created_at`        TIMESTAMP NOT NULL DEFAULT current_timestamp(),
  `last_sync_at`      TIMESTAMP NULL DEFAULT NULL,
  `last_error`        TEXT DEFAULT NULL,
  PRIMARY KEY (`id`),
  UNIQUE KEY `uq_o365_account_user_upn` (`user_id`,`upn`),
  KEY `ix_o365_account_user` (`user_id`),
  KEY `ix_o365_account_status` (`status`),
  CONSTRAINT `fk_o365_account_user` FOREIGN KEY (`user_id`) REFERENCES `users` (`id`) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

-- Push lane (Graph change-notification subscription) columns. Added after the initial
-- release, so applied as idempotent ADD COLUMN IF NOT EXISTS (MariaDB 10.0.2+) against the
-- existing o365_account table.
ALTER TABLE `o365_account` ADD COLUMN IF NOT EXISTS `subscription_id`     VARCHAR(128) DEFAULT NULL;
ALTER TABLE `o365_account` ADD COLUMN IF NOT EXISTS `subscription_expiry` TIMESTAMP NULL DEFAULT NULL;
ALTER TABLE `o365_account` ADD COLUMN IF NOT EXISTS `subscription_state`  VARCHAR(64) DEFAULT NULL;
ALTER TABLE `o365_account` ADD COLUMN IF NOT EXISTS `sync_requested_at`   TIMESTAMP NULL DEFAULT NULL;
-- Find the account a Graph notification belongs to (keyed by subscription id).
CREATE INDEX IF NOT EXISTS `ix_o365_account_sub` ON `o365_account` (`subscription_id`);
-- The sync daemon's fast "dirty" scan.
CREATE INDEX IF NOT EXISTS `ix_o365_account_dirty` ON `o365_account` (`sync_requested_at`);

CREATE TABLE IF NOT EXISTS `o365_folder` (
  `id`               INT(10) UNSIGNED NOT NULL AUTO_INCREMENT,
  `account_id`       INT(10) UNSIGNED NOT NULL,
  `graph_folder_id`  VARCHAR(512) NOT NULL,
  `local_folder_eid` VARCHAR(32) DEFAULT NULL,
  `display_name`     VARCHAR(255) NOT NULL DEFAULT '',
  `delta_link`       TEXT DEFAULT NULL,
  `last_sync_at`     TIMESTAMP NULL DEFAULT NULL,
  PRIMARY KEY (`id`),
  UNIQUE KEY `uq_o365_folder_acct_gid` (`account_id`,`graph_folder_id`(191)),
  CONSTRAINT `fk_o365_folder_acct` FOREIGN KEY (`account_id`) REFERENCES `o365_account` (`id`) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS `o365_ledger` (
  `account_id`       INT(10) UNSIGNED NOT NULL,
  `msg_hash`         CHAR(64) NOT NULL,                 -- sha256(graph_message_id)
  `graph_message_id` VARCHAR(512) NOT NULL,
  `local_mid`        VARCHAR(64) DEFAULT NULL,
  `synced_at`        TIMESTAMP NOT NULL DEFAULT current_timestamp(),
  PRIMARY KEY (`account_id`,`msg_hash`),
  CONSTRAINT `fk_o365_ledger_acct` FOREIGN KEY (`account_id`) REFERENCES `o365_account` (`id`) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

-- Reverse sync (HubMail -> Graph): queued user actions in webmail to write back to O365.
-- The webmail BFF enqueues one row per action; the sync daemon drains pending rows.
CREATE TABLE IF NOT EXISTS `o365_reverse_op` (
  `id`                  INT(10) UNSIGNED NOT NULL AUTO_INCREMENT,
  `account_id`          INT(10) UNSIGNED NOT NULL,
  `internet_message_id` VARCHAR(512) NOT NULL DEFAULT '', -- RFC822 Message-ID (correlation key)
  `op`                  ENUM('read','flag','delete','move') NOT NULL,
  `args`                TEXT DEFAULT NULL,                 -- JSON, op-specific
  `status`              ENUM('pending','done','failed') NOT NULL DEFAULT 'pending',
  `attempts`            INT(10) UNSIGNED NOT NULL DEFAULT 0,
  `last_error`          TEXT DEFAULT NULL,
  `created_at`          TIMESTAMP NOT NULL DEFAULT current_timestamp(),
  `updated_at`          TIMESTAMP NOT NULL DEFAULT current_timestamp() ON UPDATE current_timestamp(),
  PRIMARY KEY (`id`),
  KEY `ix_o365_revop_drain` (`status`,`account_id`),     -- the daemon's pending-op scan
  CONSTRAINT `fk_o365_revop_acct` FOREIGN KEY (`account_id`) REFERENCES `o365_account` (`id`) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
