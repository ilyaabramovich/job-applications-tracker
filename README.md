# Job Applications Tracker

A Google Apps Script, bound to a Google Sheet, that turns Gmail threads labelled `Job-Applications` into:

- **Email Log**: one row per Gmail thread
- **Applications**: one row per company + role, merged across threads, with a Status (Applied, Hold, Interview, Offer, Rejected)
- **Status History**: one row per Status change, from email sync or from a manual edit

Terms are defined in [GLOSSARY.md](GLOSSARY.md).

## Setup

### 1. Gmail

Create a label named exactly `Job-Applications`. Apply it to job-application emails, by hand or with a Gmail filter.

### 2. Spreadsheet

Create a Google Sheet with three tabs. Row 1 is a header row; the script reads and writes from row 2. Column order matters, header text does not.

| Tab | Columns A → |
|---|---|
| `Email Log` | Date, Company, Role, Subject, Status, Sender, Link, Thread ID |
| `Applications` | First Date, Latest Date, Company, Role, Highest Stage, Status, Message Count, Latest Subject, Link, Thread ID |
| `Status History` | Company, Role, From Status, To Status, Date, Source |

### 3. Script

Open the sheet → **Extensions → Apps Script**. Copy the script ID from **Project Settings**, then:

```sh
pnpm install
pnpm exec clasp login
cp .clasp.json.example .clasp.json
# put your script ID in .clasp.json → "scriptId"
pnpm push
```

`pnpm push` compiles `src/` to `dist/` and uploads it.

Set `timeZone` in [src/appsscript.json](src/appsscript.json) to yours (it is `Asia/Jerusalem`). Dates in the sheet use it.

### 4. Setup

In the Apps Script editor, run `setup` once by hand. It asks for Gmail, Sheets and trigger permissions, then:

- replaces this project's triggers with an hourly `main` (the Sync run) and an `onStatusEdit` edit trigger, which logs manual Status edits on the Applications tab to Status History
- adds the Status dropdown (`Applied, Hold, Interview, Offer, Rejected`) to the Applications **Status** column. Other values are ignored by the Status History log.

Rerun `setup` if you add rows past the sheet's current size, so the new rows get the dropdown.

## How it works

- Each Sync run reads only threads with messages since the last run. The time is stored as script property `LAST_SYNC_MS`.
- Company, role and Status are guessed from sender, subject and body ([src/parsers.ts](src/parsers.ts)). Fix a wrong company or role by editing the Email Log row; later syncs use your values.
- Threads with the same company + role merge into one Application.
- An email never moves a Status back to Applied, and Rejected never counts as progress for Highest Stage. A manual edit always wins.

## Known limits

- **Labelling an old thread later**: if you label a thread after a sync, and all its messages are older than that sync, the next sync misses it. To pick it up, delete the `LAST_SYNC_MS` script property (Project Settings → Script Properties) and run `main`. That re-reads every labelled thread; already-logged threads are updated in place, not duplicated.
- **Apps Script's 6-minute limit**: a full re-read of many hundreds of threads can hit it.
- **Edits during a sync**: a Status edit made while a sync runs is kept. Other cells edited on a row that sync is updating at the same moment may be overwritten.

## Development

```sh
pnpm build   # type-check and compile to dist/
pnpm test    # build and run the tests
pnpm push    # build and upload
pnpm open    # open the Apps Script editor
```

All `src/*.ts` files share one global scope (Apps Script has no modules). Don't use `import`/`export`.
