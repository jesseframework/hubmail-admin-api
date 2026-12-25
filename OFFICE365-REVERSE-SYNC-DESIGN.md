# Office 365 reverse sync (HubMail → Graph) — design

**Status:** design + Graph write layer built (inert) on `feat/office365-reverse-sync`. Rest held for Jervis's go on the forks below.
**Date:** 2026-12-25

Today sync is one-way: Graph → gromox store (delta pull + push-lane for new mail). This adds the
reverse lane: a user's action in HubMail webmail (mark read, flag, delete, move) propagates back to
their Office 365 mailbox, so the two stay consistent like a real Outlook/OWA pairing.

## What the existing code forces (not choices — constraints found in the code)

1. **No local↔graph id map exists.** `O365Ledger.localMID` is declared but **never written** (NULL for
   all 152k rows). The ledger only dedups by `sha256(graph id)`. So reverse ops **cannot** map a local
   message to its Graph id via the ledger.
   → **Correlate by RFC822 `internetMessageId` (Message-ID).** It's in every injected MIME, readable by
   the webmail BFF over EWS, `$select`ed in the forward delta, and filterable in Graph. Built:
   `office365.findMessageIDByInternetID()`. Works for all existing + future mail, no migration/backfill.

2. **Writes need `Mail.ReadWrite`.** Current `DEFAULT_SCOPES` is read-only (`Mail.Read`). Graph write
   calls 403 without it. **This is the hard gate** → see Decision 1.

3. **Single-writer stays intact + no echo loop.** The sync daemon is the only `mt2exm` writer; reverse
   ops only do Graph writes (no local store writes), so no new concurrency. Forward sync skips any
   message already in the ledger (`if h in seen: continue`), so a reverse `isRead` PATCH that later
   surfaces in the forward delta is **not** re-injected — no loop, no echo-suppression needed for v1.

4. **Token + refresh logic live in the worker**, not the BFF/endpoint → the worker must be the thing
   that calls Graph for reverse ops too.

## Architecture (BFF enqueues; worker drains)

```
webmail BFF mutation (markread/flag/delete/move succeeds locally over EWS)
  └─ fire-and-forget POST admin-api /office365/svc/reverse
       { X-Internal-Token, X-Act-As: <email>, internetMessageId, op, args }
          └─ endpoint: resolve acting user → connected O365 account(s);
             INSERT o365_reverse_op (pending); return 202 fast
                └─ sync daemon loop drains pending ops:
                     fresh access token → findMessageIDByInternetID → Graph write
                     (_graphWrite PATCH/move/delete) → mark done | retry w/ backoff
```

- **New table `o365_reverse_op`** (queue): `id, account_id, internet_message_id, op, args(JSON),
  status(pending|done|failed), attempts, last_error, created_at, updated_at`. Idempotent `CREATE TABLE
  IF NOT EXISTS` DDL (same apply pattern as the forward tables; inert to the running image).
- **Why a queue, not inline in the endpoint:** keeps the BFF response instant; puts the Graph call in
  the one process that holds tokens + refresh; survives Graph 429/503 with retry; preserves single-writer.
- **Op dispatch is data-driven** — `op` is a string keyed into a dispatch dict, so the op SET (Decision 2)
  is a config detail, trivial to widen/narrow later.

### Operation mapping (all built in `tools/office365.py`, inert)
| webmail action | Graph write |
|---|---|
| read / unread | `PATCH /me/messages/{id} {isRead}` |
| flag / unflag | `PATCH /me/messages/{id} {flag:{flagStatus}}` |
| delete (trash) | `POST /me/messages/{id}/move {destinationId:"deleteditems"}` (soft, default) or `DELETE` (hard) |
| move to folder | `POST /me/messages/{id}/move {destinationId:<graphFolderId>}` — map local→graph via `O365Folder` |

**Out of v1:** *send* and *draft* — mail composed in HubMail goes out via HubMail SMTP, not the O365
account; mirroring into O365 Sent/Drafts is a separate feature (Graph createMessage/send or Sent append).

## Decisions needed (the forks)

1. **Scope / re-consent (go/no-go).** Reverse writes need `Mail.ReadWrite`. Each pilot org must add it to
   their Entra app's delegated perms, and **every connected user must reconnect** (a `Mail.Read` refresh
   token is not upgraded in place). Proceed with that, or keep read-only for now?
2. **Which ops in v1?** read/unread · flag · delete→trash · move-between-folders. (Move adds the
   local→graph folder-id mapping wrinkle; the other three are clean.)
3. **Delete semantics:** soft (move to Deleted Items, recoverable — recommended) vs hard Graph DELETE.

## Build state
- ✅ Graph write methods + `findMessageIDByInternetID` + `REVERSE_SCOPES` — `tools/office365.py`, py_compile OK, **inert** (nothing calls them).
- ⏸ Held for go: `o365_reverse_op` ORM + DDL · worker drain loop · `/office365/svc/reverse` endpoint · webmail BFF enqueue (+ carry `internetMessageId` on list items) · admin-web/scope note. **No deploy.**
