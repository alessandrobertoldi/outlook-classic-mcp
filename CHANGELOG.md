# Changelog

All notable changes to this project are documented here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/);
versions follow [Semantic Versioning](https://semver.org/).

## [1.2.0] - 2026-12-03

For mailboxes kept aligned with a mail server by a sync connector: a draft is handed to the user only after the
synchronisation has settled, and its sent copy is filed in the draft's own mailbox. Tested end to end on a real
profile (86 checks).

### Added
- **`draft_ready(id)`** (tool 33) and `"draft_ready_wait_seconds"` / `"draft_settle_seconds"`. With the wait on, a new
  draft answers `"ready": false`; the agent calls `draft_ready` until the draft has been synchronised (change key,
  modification time, size or sender changed) and has then stayed unchanged for the settle time, or until the wait is
  over. Each call is short (30 s at most) and polls Outlook with separate brief jobs, so Outlook is never blocked.
  The ready answer carries the text and the encoding of the draft, so nothing has to open the draft again after it is
  declared ready. Meanwhile every other tool refuses to open that draft. Off by default (0): nothing changes.
- **`"sent_copy_in_mailbox"`** (default true): drafts carry `SaveSentMessageFolder` = the Sent Items of their own
  mailbox, set before the single write. `create_draft`, `create_reply_draft` and `draft_ready` report `sent_folder`.
- The log says when a reply draft needed a second write after the move (recipients or sending account put right).
- `test_accents.py` tests `draft_ready` on the real profile and prints how long the synchronisation took and whether
  the sent-copy folder survived it. 13 new unit tests (67 in all).

## [1.1.1] - 2026-11-24

### Fixed
- **Accented letters of a draft could reach the recipient corrupted** ("già" as "giÃ "). Outlook, left to select the
  encoding of outgoing messages by itself, stores a draft in a legacy code page whenever its text fits one: a draft
  with Western accented letters only, or a reply to a mail written in ISO-8859-1. `InternetCodepage` set by the server
  is overridden when the draft is saved. A sync connector of a third-party mail server then returned such drafts with
  the bytes converted and the code page label unchanged. Reproduced on a real profile, for new drafts and for
  replies; drafts stored as UTF-8 were never affected. The server now adds one invisible character (ZERO WIDTH SPACE,
  U+200B) after the text it writes, which makes Outlook choose UTF-8 on its own. It can be switched off with
  `"utf8_marker": false`.
- 1.1.0 did not catch it because the end-to-end test read the drafts back at once, before any synchronisation, and
  its test text contained a euro sign and typographic quotes, which force UTF-8 by themselves. `test_accents.py` now
  also creates drafts with Western accented letters only and reads them again after the synchronisation (`--quick`
  skips the wait).

### Added
- `create_draft` and `create_reply_draft` answer with `encoding`: the code page Outlook really stored, and a warning
  when it is not UTF-8.

### Fixed (messages)
- `create_draft` called with a name instead of an address ("Mario Rossi") answered "it contains a space, a line break
  or a hidden character": true, but no help. It now says that the text is not a bare e-mail address and that the
  contact has to be looked up with `search_contacts`. Hidden characters keep their own message.

## [1.1.0] - 2026-11-24

Reviewed by an independent reviewer with no context before release; the findings are fixed in this version.
The project is now declared **beta** in the README: in daily use, still being tested and improved, tried on one
environment only.

### Changed
- **`create_draft` accepts bare e-mail addresses only** in `to` and `cc`. Names and `Name <address>` forms, accepted
  until 1.0.0, are refused: Outlook resolves a name against every address book of the profile, so a contact planted
  earlier, a partial match or a distribution list could put on the To line someone the user does not expect. Look the
  address up with `search_contacts` and pass that.
- The default font of text drafts is Aptos 12 pt (it was Calibri 11 pt); see `draft_font` below.

### Fixed
- Drafts could bounce with "recipient not resolved" when the user sent them, and a mail server that syncs Drafts
  could report sync conflicts on them: `create_draft` and `create_reply_draft` wrote the recipients as plain text and
  never asked Outlook to resolve them. Recipients are now resolved before the draft is saved.
- `create_reply_draft` saved the reply in the Drafts of the profile's default store and then moved it to the mailbox
  of the original mail: two writes on two servers, and a copy that could arrive with unresolved recipients. The reply
  is now normally written once, straight into the right Drafts; the old save-then-move path remains only as a
  fallback, and the answer says which one was used (`placement`).
- `create_reply_draft` did not set the sender: the reply now carries the account of the mailbox the original lives in.
- `create_reply_draft` on a delivery report or another item that is not a mail failed with a raw COM error: it is now
  refused with a message that says why.
- `test_accents.py`: replied to the latest item of the Inbox whatever it was and crashed on a delivery report (it now
  picks the latest real mail); stopped when the first save folder and the first attach folder were the same folder;
  left its reply draft, a reply to a real mail, in Drafts.

### Security
- What is saved is compared with what was asked. After resolution every recipient must be resolved, carry a single
  SMTP address and be exactly one of the requested ones, with the same kind (To, Cc): otherwise nothing is saved. A
  recipient that resolves without an address (a distribution list) is refused.
- Reply recipients are recorded by address on the unsaved reply and never rebuilt from a display name, which in a
  reply is text chosen by the sender of the original mail, nor resolved by name against the address book. If the
  saved draft does not carry exactly the recorded recipients it is rebuilt from the recorded addresses, and discarded
  if that fails. A reply with no recipient, or with a recipient that has no single address, is refused before saving.
- Hidden characters in a recipient are refused: line breaks, control and format characters (direction overrides,
  zero-width marks), any kind of space. At most 100 recipients per draft.
- No orphan drafts: if Outlook fails while writing a reply and a copy may have been left behind, the tool stops and
  says so instead of writing a second one; a draft that cannot be removed is reported as such, not as "discarded";
  every discarded reply is written to the audit log. The answer and the audit log list the saved recipients.
- HTML reference filter for drafts: references hidden behind HTML entities (`&#92;&#92;host`, `fi&#108;e:`), a space
  after the quote in `url('...')` and backtick-quoted attributes are now refused too.
- The `draft_font` setting ends up in a style attribute: it is validated at start-up (plain font names, a real number
  from 6 to 36, a real true/false, no unknown keys) and is never taken from a tool argument.

### Added
- `draft_font` in `config.json` (default Aptos 12 pt with Arial, Helvetica, sans-serif as fallbacks): the text the
  server writes into drafts carries an explicit font. In HTML drafts it is added only to block elements whose inline
  style sets no font, and not at all when the HTML brings its own style sheet. Before, HTML drafts had no font at all.
- `recipients`, `recipients_resolved` and (for replies) `placement` in the answers of the draft tools.
- 28 new unit tests (50 in all), among them the reply draft against a fake profile (where it is written, how often,
  to whom, what is left behind on failure), and 17 new end-to-end checks in `test_accents.py` (73 in all).

### Known limits
- A bare address that Outlook resolves to an Exchange directory entry with a different primary address (an alias)
  is refused with a message that shows both: pass the primary address.
- The behaviour of moving an unsaved reply between two mail stores was verified on one Outlook (2024, one profile
  with two accounts). `placement` tells what your Outlook did.

## [1.0.0] - 2026-11-10

First tagged release, after two independent security reviews.

### Security
- Paths from the agent are checked as text before any disk or network access: UNC, `\\?\`, device paths, alternate
  data streams, reserved names and traversal are refused without Windows ever contacting a host.
- Draft attachments only from `attach_folders` (explicit; absent = no attachments); `.msg` and `.sha256` never attached.
- HTML drafts that reference a network, local or script URL are refused.
- Saved attachments: cleaned names (direction marks, trailing dots, reserved names), dangerous types neutralised with
  `.txt`, Mark of the Web, atomic file-name reservation (never overwrite, no race).
- Phase 1 is read-only in fact: saving files and changing the read flag need phase 2.
- Only the mailboxes listed in `config.json` are reachable, even by exact store name; other store names are not exposed;
  stores with duplicate names are refused.
- COM worker: a request that times out before starting is cancelled; new requests are refused while Outlook is stuck.
- `send_alert`: recipient checked on the resolved SMTP address, hourly limit persisted on disk, audit before sending.
- Unread flag restored in `finally`; contact e-mail and phone changes logged with old and new values.
- `install.ps1`: UTF-8 everywhere, pinned `requirements.txt`, asks before replacing an existing `outlook` entry.
- `SECURITY.md` and a "Security model" section in the README.

### Added
- `save_mail` (.msg with transport headers and SHA-256 fingerprint), `read_mail(headers=true)`, fingerprints for
  `save_attachments`, recurring series and single occurrences in the calendar tools.
- `test_unit.py` (runs anywhere, no Outlook) and a GitHub Actions workflow; `test_accents.py` with 56 end-to-end checks.
- `server_version` in `outlook_status`; `OUTLOOK_CLASSIC_MCP_CONFIG` to point the server at another config file.

### Fixed
- DST handling in DASL date filters; `list_events` no longer returns one row past the end date.

## [0.1.0] - 2026-11-09

First public version (English tool names), Italian README.
