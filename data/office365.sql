-- SPDX-License-Identifier: AGPL-3.0-or-later
-- SPDX-FileCopyrightText: 2026 Future Edge Technology Inc (HubMail)
-- Office365 (Microsoft Graph) mailbox-sync tables.
-- Applied out-of-band at deploy (grommunio ships schema via gromox-dbop; this is a
-- HubMail add-on, so it is applied as an idempotent migration against the admin DB).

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
