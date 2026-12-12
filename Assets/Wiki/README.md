# Wiki mirror

This folder is the **source of truth for the GitHub Wiki**. Every `.md` file here (except this
README and `!sync-status.md`) corresponds to one Wiki page of the **same name**, and its content is
what that page should contain.

> [!IMPORTANT]
> The Wiki itself is updated **by hand**. Nothing here publishes automatically - GitHub gives no
> way to push a folder in this repository to the Wiki. Editing a file here changes what the page
> *should* say; the page only changes when the project owner copies it across.

The published documentation lives at
[the Wiki](https://github.com/HovKlan-DH/Classic-Repair-Toolbox/wiki).

## Why this folder exists

The Wiki is a separate git repository with no pull requests, no review and no link to the code it
describes. Keeping the text here means a documentation change travels with the commit that made it
necessary, and can be reviewed like any other change - while the Wiki keeps the integrated,
easy-to-read presentation the project owner wants for readers.

The cost of that split is one manual step, described below.

## Filenames ARE page names

A Wiki page's name comes from its filename, so the two must match **exactly**, capitals included:

| This file | Wiki page |
| --- | --- |
| `Board-JSON.md` | `.../wiki/Board-JSON` |
| `MiniPro-programmer.md` | `.../wiki/MiniPro-programmer` |
| `Home.md` | the Wiki's front page |

**Do not rename a file here** unless the Wiki page is renamed to match in the same sitting.
Renaming one without the other silently breaks every link that points at it, including the
in-app help buttons (see below).

## Links and images use WIKI syntax, not repository syntax

These files are written to be **pasted into the Wiki**, so they follow the Wiki's own conventions
rather than this repository's:

- **Internal links have no path and no extension**: `[Board JSON](Board-JSON)`, never
  `[Board JSON](./board-json.md)` and never a full `https://github.com/.../wiki/...` URL. A relative
  path breaks the moment it is pasted into a page, and an absolute one is 65 characters of noise
  that breaks if the repository ever moves.
- **Images stay as `<img>` tags pointing at their `user-attachments` URL**, exactly as the Wiki
  holds them. Text pasted into a Wiki page cannot carry an image file with it, so the URL must
  survive the paste untouched.

`images/` holds reference copies of those images so they are versioned and cannot be lost if the
upload URL ever disappears. **The Wiki does not read from this folder** - it is a backup, not a
source. Repointing a page at it would break the image.

## Page conventions

Every page opens the same way, so a reader knows where they are:

```markdown
[Wiki Home](Home) · [Parent page](Parent-Page)

One or two lines: what this page gets you.

---
```

- **No `#` H1.** The Wiki renders the page name as the title already, so an H1 in the body just
  says it twice. Sections start at `##`.
- **The breadcrumb comes first, then the summary**, then a `---` rule.
- **No "Go to Wiki Home" footers.** `_Sidebar.md` is rendered by GitHub on every page and does that
  job; a hand-maintained footer rots (it was missing from 9 of 24 pages before).
- **The app is `CRT`** - not `_CRT_`, not "the application", not "the app".
- **Bold for anything clickable** (**Add worklog**), **backticks for literal text** you type or a
  file, folder or column name (`Board label`).
- **Tabs are quoted**: the "Configuration" tab.
- **A task page ends with an "If it does not work" table.** Symptom on the left, likely cause on the
  right. This is the most-used thing on the pages that have it.
- **`> [!WARNING]` only for "you will lose work or it will silently not work"**, `> [!NOTE]` for
  everything else. Nothing else.

## Updating a page

1. Edit the `.md` file here, in the same commit as whatever code change made it necessary.
2. When ready to publish, open [`!sync-status.md`](./%21sync-status.md). It lists every file still
   waiting to be pasted, and where in the Wiki each one lives - it is generated at the end of every
   turn, so it needs no double-checking first.
3. Open the Wiki page it names, select all, paste the file's contents, save.
4. Confirm, so [`!sync-status.md`](./%21sync-status.md) can be brought up to date.

## Pages deliberately NOT mirrored here

Six Wiki pages are not in this folder. They are orphans - nothing links to them, and each is
superseded by a page that is here:

| Wiki page | Superseded by |
| --- | --- |
| `Documentation` | the individual data-file pages |
| `Data-files` | `Explanation-of-data-files` and its children |
| `Compiling-yourself` | `Compiling-yourself-from-source` |
| `Classic-Repair-Toolbox-documentation` | `Home` |
| `Contribute-data` | the "Contribute" tab itself (CRT 4.0) |
| `MiniPro-programmer-how‐to` | `MiniPro-programmer` |

They still exist in the Wiki and are untouched. If any should be kept alive, mirror it here first
so it stops being edited in two places.

## Pages removed at CRT 4.0

CRT 4.0 explains itself on screen (the 4.0 plan: "The Wiki shrinks to installing, the reference
pages, and the six pages installed CRTs open"), so these fourteen pages were taken out of this
folder on 2026-10-29, and **deleted from the live Wiki on 2026-11-23**, CRT 4.0.0's release day -
together with `Contribute-data-via-GitHub`, an orphan telling people to send a new board's Excel files
as a pull request:

| Wiki page | What took its place |
| --- | --- |
| `Schematics-tab`, `Overview-tab`, `Resources-tab`, `Oscilloscope-tab`, `Configuration-tab`, `Feedback-tab`, `About-tab` | The tabs themselves; `Getting-started` gives the tour |
| `Contribute-tab`, `Drafts-tab`, `Contribute-data-via-CRT`, `Add-new-board-with-KiCad-data` | The "Contribute" tab, which walks a contributor through a change and a new board |
| `Main-Excel`, `Board-Excel` | `Explanation-of-data-files` and `Board-JSON` - the Excel data is frozen for CRT 2 and 3 |
| `Scope-baseline-folder` | A component's scope baselines on the "Contribute" tab |

None of them is opened by a button in a released CRT (see below). Do not add them back without the
project owner asking.

## The in-app help links

These nine Wiki pages are opened by buttons in the shipped application - "?" icons up to CRT 3,
**Learn more** from CRT 4:

| Page | Opened from |
| --- | --- |
| `Workbooks-tab` | Configuration tab, beside "Enable "Workbooks" tab" (the tab was "My Devices" from 2026-11-06 to 2026-11-08; the page kept its name) |
| `MiniPro-programmer` | Configuration tab, beside "Enable MiniPro programmer functionality"; and the component popup, beside "Test IC with MiniPro programmer" |
| `Controlling-oscilloscope-with-keyboard` | The virtual oscilloscope, beside its keys (CRT 4.0: the component popup, beside "Numpad controls oscilloscope", which went in CRT 4.1) |
| `Synchronize-oscilloscope` | Component popup, beside "Synchronize oscilloscope" |
| `Maintainer-tab` | Configuration tab, beside "Enable Maintainer tab" |
| `View-boards-from-online-source` | Configuration tab, beside "View boards as published online (hide my draft changes)" |
| `Table-view` | The table view's toolbar, beside "Replace" (CRT 4.0) |
| `Oscilloscope-model` | The "Oscilloscope" tab's model editor, beside every value - each opening its section (CRT 4.1) |
| `Information-collected` | Configuration tab, beside "Send anonymous usage statistics" (CRT 4.1) |

Renaming or deleting one of those pages breaks a button in a released build, which no update can
fix for versions already installed.

The page names live in `AppConfig` (`WikiPageWorkbooks`, `WikiPageMiniPro`, `WikiPageScopeKeyboard`,
`WikiPageScopeSync`, `WikiPageMaintainer`, `WikiPageViewOnlineSource`, `WikiPageTableView`,
`WikiPageOscilloscopeModel`, `WikiPageInformationCollected`), so there is one place to
change and one place to grep. `WikiHelpPageNamesTests` asserts each of them still matches a file in
this folder - so a rename that forgets a button fails the suite instead of shipping.
