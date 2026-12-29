# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

It holds the RULES and the TRAPS - what must stay true, and what broke before. The history of how
each came about is in git; a dated "(owner decision, 2026-...)" marks something the project owner
settled, which is not to be re-argued without asking.

## What this is

Classic Repair Toolbox (CRT) is a cross-platform (Windows/Linux/macOS) Avalonia desktop app that helps
hardware enthusiasts diagnose and repair vintage computers. It presents schematics, component data,
oscilloscope baselines, and interactive KiCad traces for a curated set of hardware (mostly Commodore,
plus Amstrad and ZX Spectrum boards). It also drives real test equipment: SCPI oscilloscopes over TCP
and a MiniPro USB IC programmer/tester. Users improve the data from inside CRT (the Contribute
tab); maintainers review it in CRT's Maintainer tab, and the contribution service (CRT.Server)
publishes it to the BETA data and then to the stable data. The iPhone and iPad app shows the same data.

## Where things are

One repository, a folder per part (owner request, 2026-12-27: "I want everything embedded", "logically arranged";
until then `src/` and `tests/` held the desktop CRT, the server and their library together, and the phone app was the
repository HovKlan-DH/CRT-iPhone). Older notes and commits name the old paths.

- `desktop/` - CRT itself: `src/CRT.App/` and its three test projects in `tests/`.
- `server/` - the contribution service: `src/CRT.Server/`, `tests/CRT.Server.Tests/`.
- `shared/` - what those two share: `src/CRT.Data/`, `tests/CRT.Data.Tests/`, and `tests/CRT 3 Excel data/`.
- `mobile/` - the iPhone and iPad app, and the Android app begun: its own `src/`, `tests/`, `store/`, `tools/`, version,
  `CHANGELOG.md` and package versions (`Directory.Build.props` and `Directory.Packages.props` reach only what is
  under them, so they stay in `mobile/`). **Its rules are in [mobile/CLAUDE.md](../mobile/CLAUDE.md) - read it before
  changing anything there.** `mobile/CRT-Mobile.slnx` has the iPhone app too, which builds only on a Mac with Xcode,
  and the Android app, which needs .NET's Android workload and Google's SDK, which GitHub's machines are not given;
  the main solution has the rest of it, so its tests run with all the others.
- `Assets/` - the board data, the icons, the Wiki's mirror. `tools/` - the flake hunt.
- `CHANGELOG.md`, `LICENSE.txt` and `README.md` at the root are the desktop CRT's.

**`mobile/` must never reference CRT.Data as it is**: CRT.Data uses EPPlus, whose licence is not the GPL's, and the
permission for it is in the root's `LICENSE.txt`, not in `mobile/LICENSE`, which has one for app stores instead.
Sharing code with the phone app means moving that code out of CRT.Data, into a library without EPPlus, first.

## One change, every side of it

**This is one system in five parts, and a change to shared behaviour is not done until every
part that shares it has been changed in the SAME session.** The parts are the CRT desktop app
(`desktop/src/CRT.App/`, including the Maintainer tab and, in `desktop/src/CRT.App/Controls/`, the controls the
Contribute and Maintainer tabs share), the contribution service (`server/src/CRT.Server/`), the shared library
they both reference (`shared/src/CRT.Data/`), the board DATA itself (`Assets/Data/`, and the published
trees the server writes), and the phone app (`mobile/`). **The phone app compiles against none of the others**: it
reads the published data and repeats their rules in code of its own, so nothing fails to build when one side moves -
[mobile/CLAUDE.md](../mobile/CLAUDE.md), "The data is the desktop CRT's public API", lists each rule it repeats.

**"Board", never "system"** (owner decision, 2026-10-09: "rename everything, code too"). One entry
of the drop-down lists - "Commodore / C64 / 250407" - is a BOARD, in every word a person reads, in
code, routes (`/api/review/boards/...`), JSON fields (`boardId`), the database (`boards`, `board_id` -
migration 0020) and the Wiki. "System" is left only where it means something else (the operating
system, a file system, systemd, a video system, SCPI's "system error") and where renaming would lose
data: names ALREADY STORED keep their old spelling on purpose - a draft marker's `SystemKey` and
`NewSystem`, a receipt's `SystemId`, the settings' `maintainerLast...SystemId`, `BoardView.SystemId`
(older CRTs still send it), the retired `system.json`, and every applied migration. Never "fix" those.
A name the DATABASE stores inside JSON is the exception that moved: 0020 rewrites
`submission_changes.changes_json`'s `IsNewSystem` to `IsNewBoard` - renaming a member of a type the
server keeps as JSON needs such a rewrite in the same migration (`BoardNamesMigrationTests`).

**The compiler covers less of this than it looks.** Both applications reference `CRT.Data`, so a
changed signature fails the build everywhere at once. The dangerous surfaces are the ones it CANNOT see:

- **HTTP routes and JSON field names.** A renamed endpoint or JSON property compiles on both sides
  and fails at runtime, in the user's hands. **The review API's bodies are CRT.Data's
  `ReviewApiContract` records**: a request is one record both ends use, an answer is a record the
  server returns and the Maintainer tab parses, and CRT.App.Tests' `ReviewWireContractTests` puts each
  answer through the server's JSON settings and the real parser. A new route gets its records there
  and a case in that test.
- **The workbook schema.** `BoardWorkbookSchema` names the columns the reader reads and the writer
  writes. A column added on one side only is silently blank on the other.
- **On-disk formats.** The data tree's layout, the JSON sidecar, the draft folder, the sync manifest.
- **Vocabulary the user reads.** A state name, a status word or a date format that appears in more
  than one place must change everywhere at once (CRT.Data holds the shared wordings:
  `MaintainerScreenWording`, `ConfigurationWording`, `OneSubmissionInBeta`, `StablePublishing`, ...).

**So before finishing a change to anything shared, ask which of the five parts also speak it, and
change them together.** If one genuinely cannot be changed yet, say so in the turn summary.
**A shared change needs a test that would fail if only one side moved** - a test per side, each
asserting its own half, passes happily while the halves disagree.

**The website's own pages are not part of this project** (owner decision, 2026-10-05): the old PHP
pages on classic-repair-toolbox.dk are retired and are not mentioned in code comments or documents.
The service still answers the old ADDRESSES that CRT 2.x posts to (see "Installed CRTs keep
working"). The site's files are edited where they are served, through the Z: drive -
`Z:\mydir\http\classic-repair-toolbox.dk`, never the UNC path (owner request, 2026-10-12; the local
mirror `Assets/Webserver/` was deleted that day). That folder is a git repository of its own with its
own CLAUDE.md - read it before changing anything there. **One page there reads this project's
database directly**: the Fun facts page (`public_html/funfacts/`) queries `crt_board_views`,
`crt_update`, `crt_statistics` and `crt_versions`, so a migration that renames or drops one of their
columns changes those queries in the same session (0020's `systemId` -> `boardId` ended the page with
a fatal error until 2026-10-12).

## Hands off CHANGELOG.md

**Never create, edit, rewrite, reformat or delete [CHANGELOG.md](../CHANGELOG.md) unless the
project owner explicitly asks for it in that message.** It is written by hand, in the project owner's own
words, and it is the body of every GitHub Release - an "improvement" there is not a small edit, it
is words the project owner never wrote going out under their name.

This holds even when a change would normally warrant a changelog entry, and even when the file
already has uncommitted edits in it (those are the project owner's, in progress). Do not touch it as a
"finishing touch" on a feature, do not tidy its formatting, and do not stage, commit, revert or
`git checkout` it. If you think an entry is needed, say so in your summary and let the project owner
write it. "Update the changelog" from the project owner is the only permission - and it covers that
one request, not the rest of the session.

## Code reviews: what each severity means here

**The review format is the global one in `~/.claude/CLAUDE.md`, the same in every project** (owner
request, 2026-10-15): every finding rated with a **Severity** and a **Criticality** (Must fix,
Should fix, Nice to have), the findings as a table `# | Finding | Severity | Criticality | Fix`
worst first, then a tally and a one-line verdict on whether another run is worthwhile; in
`ReportFindings`, `summary` starts with `[Severity: High | Criticality: Must fix]` and
`short_summary` with `[High/Must fix]`. It replaced this project's own `[High]` prefix, `Severity:
0 Critical, ...` tally and stop signal (2026-09-29) - a global hook refuses findings without both
ratings, so the old prefix alone would now be sent back. Every code review is a security review
too, its findings in the same table marked "Security:", and `/security-review` uses the same format.
This section only says what the levels MEAN in this project. `/simplify` is not a review (it
applies its fixes) and carries no ratings.

| Severity | Means, in this project |
| --- | --- |
| **Critical** | Data loss or corruption (a user's drafts or workbooks, the published data trees, the database), a security hole someone can actually reach and exploit, or a crash on a path people use every day. Fix before anything is released or deployed. |
| **High** | Wrong behaviour a user, contributor or maintainer WILL meet: a stuck state that never clears, a publish or submission that fails, a mail not sent, a crash on a rarer path. |
| **Medium** | Wrong only in an edge case, a real performance cost, text that misleads, a latent bug that needs another change to go off, or a hardening gap with no known way to exploit it. |
| **Low** | Duplication, logic in the wrong place, naming, a missing test, a log level - nothing anyone would notice in use. |

**Judge by what would ACTUALLY happen, not by what the kind of code sounds like**: a thread-safety
defect nobody can reach is Low, and a one-line wording error on a refusal the maintainer depends on
can be High. **When unsure between two levels, pick the LOWER one** unless the failure scenario
shows concretely how the higher one happens - rounding up on doubt would make every review look
serious and the verdict would never say stop. Rank findings most severe first.

## Documentation: the Wiki, mirrored in `Assets/Wiki/`

The published documentation is the **GitHub Wiki**. Its source of truth is
[Assets/Wiki/](../Assets/Wiki/) - one `.md` file per Wiki page, named **exactly** as the page is.
**The Wiki must be fully up to date with the app at every release** (owner request, 2026-10-05).

### Know who is reading: hobbyists, not professionals

**CRT's users are hobby hardware enthusiasts repairing their own vintage computers.** Some are
deeply technical; most are ad-hoc "I want to see what this is" users. As a rule of thumb **nobody
is doing this for a living and nobody earns significant income from it.**

So documentation and user-visible strings must never assume a job, a workplace, customers, clients,
billing or a trade. Write "the country you live in", "the repair", "share the write-up", "export it".
Where a page has to name the thing a workbook represents, it is **a repair**, not a job. If a
phrasing is genuinely ambiguous, ask rather than guess. This does not touch the app's own domain
nouns (a workbook holds worklogs), ordinary English "job" meaning a task, or code comments.

### How the mirror works

**Nothing publishes automatically.** The project owner copies changed files to the Wiki by hand.
Editing a file here changes what the page *should* say; the page itself changes only when they paste
it. Never tell the user a Wiki page has been updated - say which files changed and that they are
ready to be pasted.

- **Filenames ARE page names**, capitals included. Never rename one without the Wiki page being
  renamed to match.
- **These files use WIKI syntax, not repository syntax**, because they are pasted: internal links
  carry no path and no extension (`[Board JSON](Board-JSON)`), and images stay as `<img>` tags
  pointing at their `user-attachments` URL. `Assets/Wiki/images/` holds reference copies only.
- **[Assets/Wiki/!sync-status.md](../Assets/Wiki/%21sync-status.md) is GENERATED - never hand-edit
  any of it or add anything to it.** The `Stop` hook [hooks/wiki-sync-status.sh](hooks/wiki-sync-status.sh)
  rewrites it every turn: ONE table of the pages waiting to be pasted, exactly two columns - the FILE,
  and where that page lives in the live Wiki - and nothing else (owner instruction: no "changed
  since" columns, no "what changed" prose; explain changes in your turn summary instead). The Wiki
  location is DERIVED from [_Sidebar.md](../Assets/Wiki/_Sidebar.md) at hook run time (a page listed
  twice keeps its first trail; one not listed falls back to `Home`) - after restructuring the sidebar,
  re-run the hook and glance at the trails. The comparison is on CONTENT against the blob hashes in
  [.claude/wiki-synced.tsv](wiki-synced.tsv), not on commits - pages are pasted while uncommitted.
- **When the project owner CONFIRMS a paste**, run [hooks/wiki-mark-synced.sh](hooks/wiki-mark-synced.sh)
  with those page names (or `--all`). Never stamp a page they have not confirmed.
- **When asked for a sync diff**, the table IS the answer; say what changed in each page in your reply.

**Documentation changes ship in the same commit as the code they describe.** The `Stop` hook
[hooks/remind-wiki-mirror.sh](hooks/remind-wiki-mirror.sh) maps code paths to the pages that
document them and names any whose code changed while the page did not. It WARNS (whether a change
is user-visible is a judgement call). When a page starts documenting new code, add it to the `MAP`.

**Nine Wiki pages are opened by buttons in the shipped app**:
`Information-collected` (a 4.1 page - "Learn more" beside the "Configuration" tab's "Send anonymous usage statistics", owner request 2026-12-12),
`Workbooks-tab`, `MiniPro-programmer` (two buttons), `Controlling-oscilloscope-with-keyboard` (the component info window's
"Learn more" beside "Numpad controls oscilloscope" in CRT 4.0; since 2026-12-06 the virtual oscilloscope's, beside its keys -
`BaselineRunWindow.KeysHelpButton` - the popup having no oscilloscope keys),
`Synchronize-oscilloscope`, `Maintainer-tab`, `View-boards-from-online-source`, `Table-view` (the table's
"Learn more", owner request 2026-11-11: "we need to reference a Wiki, so the user can see what options there is -
e.g. how to copy/paste" - a 4.0 page, pasted on release day, 2026-11-23, with the others) and `Oscilloscope-model` (a
4.1 page - a "Learn more" beside EVERY value and heading of the "Oscilloscope" tab's model editor opening ITS SECTION,
`AppConfig.WikiSectionUrl` with `WikiAnchors.Of` its label - GitHub's anchor rule; owner request, 2026-12-04: "I would like a
"Learn more" per field on this tab, navigating to Wiki ... be elaborative in Wiki instead" - so the editor says one line a
value and the page the rest; `WikiHelpPageNamesTests` holds every label and heading to a heading of the page, a section
renamed landing at the page's top as a page renamed lands at the Wiki's). They are named
once, in `AppConfig` (`WikiPage*` plus `WikiPageUrl`). Renaming or deleting one breaks a button in
builds already installed, which no update can fix, so `WikiHelpPageNamesTests` asserts each name
still matches a file in `Assets/Wiki/`. Add an entry there for any new help button. **Since CRT 4.0
such a button reads "Learn more"** (App.axaml's `LearnMore` class - a link, underlined; the plan:
"The remaining help buttons read 'Learn more'"); the "?" icon (`HelpIconButton`) is left only where it
shows a tooltip and opens nothing.

**The Wiki is SHORT since CRT 4.0** (the plan: "The Wiki shrinks to installing, the reference pages,
and the six pages installed CRTs open"; 2026-10-29) - the screens explain themselves, so a tab or a
contributing flow gets no page of its own. Fourteen pages left the mirror then (`Schematics-tab`,
`Contribute-tab`, `Drafts-tab`, `Main-Excel`, ... - listed in [Assets/Wiki/README.md](../Assets/Wiki/README.md)),
deleted from the live Wiki on CRT 4.0.0's release day, 2026-11-23 (with the orphan
`Contribute-data-via-GitHub`); do not add them back without being asked. **The live Wiki describes 4.0 since
that day** - every page of the mirror pasted and checked against it.

**Some old Wiki pages are deliberately not mirrored** (orphans superseded by newer pages) - see
[Assets/Wiki/README.md](../Assets/Wiki/README.md). Do not add them back without being asked.

## Build, test, run, publish

- **Run the tests: `dotnet test Classic-Repair-Toolbox.slnx`** (about 3 minutes in Release, build
  included; needs no hardware, network or display)
- Build (Release, matches CI): `dotnet build Classic-Repair-Toolbox.slnx -c Release`
- Run/iterate: VS Code task `watch`, F5 in VS Code (`.vscode/launch.json`), or Visual Studio
- Self-contained publish: `dotnet publish -c Release -f net10.0 -r <rid> --self-contained` with
  `<rid>` one of `win-x64`, `linux-x64`, `osx-x64`, `osx-arm64`
- **The build configuration does not change what the app does.** Nothing may be gated on `#if DEBUG`;
  the one use left is `AppConfig.IsDebugBuild`, which is only logged. RELEASE matters for timings and
  warnings-as-errors, not behaviour.
- **Command-line switches**, all parsed once at startup the same way (case-insensitive, surrounding
  quotes stripped, first match wins, unknown arguments ignored):
  - `--data-root=<path>` - another `Data` folder (default: an AppData folder that survives Velopack
    updates). `DataManager.ExplicitDataRoot`; with it no data folder is renamed or deleted (`DataFolders`).
  - `--workbooks-root=<path>` - another folder for worklog workbooks. `WorklogManager.ResolveExplicitWorkbookRoot`.
  - `--drafts-root=<path>` - another folder for drafts. `DraftManager`.
  - `--simulate-update[=<version>]` - offer a fake update (default `99.0.0`), fake the download and
    skip the restart. `Handlers/Data/SimulationOptions.cs`. Active in RELEASE too, on purpose; the log
    shouts about it and the update notice says `(simulated)`. Set for F5 and `watch`.
  - `--demo-notices` - play every notice once after launch, narrated by the mode hint, with example
    words (`Main.NoticeDemo.cs`). Leaves a notice showing for a real reason alone. Not set for F5.
  - `--show-tours[=<version>]` - each tab's introduction tour the first time the tab is shown in the run,
    whatever was seen, remembering nothing; with a version, the tour of what came since it
    (`Main.Tours.cs`). Not set for F5 - its own launch profile, "(introduction tours)", in VS and VS Code.
- **To skip the online data sync while iterating, untick "Check for new or updated data at
  application launch" in the Configuration tab.** It is a normal user setting.
- **macOS data folder**: .NET 8+ maps `LocalApplicationData` to `~/Library/Application Support` on
  macOS (Linux: `~/.local/share`). Documentation must say so.

## Tests

**SIX test projects**, all xUnit and all run by the one `dotnet test Classic-Repair-Toolbox.slnx`, each in a
process of its own and all at once: [desktop/tests/CRT.App.Tests/](../desktop/tests/CRT.App.Tests/) (the app's `Handlers/` and the
Maintainer tab's logic in `Maintainer/`), the headless UI tests in two -
[desktop/tests/CRT.App.ContributeUiTests/](../desktop/tests/CRT.App.ContributeUiTests/) (the Contribute tab: the component pane, the
table editor, the drafts, the Submit dialog and that flow's windows) and [desktop/tests/CRT.App.UiTests/](../desktop/tests/CRT.App.UiTests/)
(every other tab and window, and `Main`) - [shared/tests/CRT.Data.Tests/](../shared/tests/CRT.Data.Tests/) and
[server/tests/CRT.Server.Tests/](../server/tests/CRT.Server.Tests/) - and the phone app's
[mobile/tests/CRT.Mobile.Tests/](../mobile/tests/CRT.Mobile.Tests/), whose rules are mobile/CLAUDE.md's: "the five"
below are the others. A test here that reads every source file takes the folders from `SourceFolders`. None needs an oscilloscope, a MiniPro, a display, a database or a
network. Read real counts off a run; do not quote them from here. **The UI tests are two projects because one Avalonia
session serves a process on ONE dispatcher thread** (owner request, 2026-11-08: "yes, do this", to running the App tests
in parallel): in one project with the rest they were 3 min 58 s of a suite nothing else could shorten, and as one
project of their own still 3 min 31 s; as two, the whole suite took 161 s instead of some 240 s. **A new UI test goes
where its tab's are, and the two stay about as long as each other** - split them again by tab, never at random, if one
grows well past the other. Helpers both App test projects use live in `CRT.App.Tests/Shared/`, the headless harness in
`CRT.App.UiTests/Shared/`, each compiled into the projects that need it (their csproj) - never a library, which would
need CRT's internals opened to it too.

**The framework is xunit v3 (4.x), as the `xunit.v3.mtp-off` package, on VSTest** - so `dotnet test`,
CI, the release gate, the Stop hook and `coverlet.collector` coverage all work as on xunit 2. Moving
to Microsoft Testing Platform is a change to all of those at once, not a package bump. **xUnit1051**
(pass `TestContext.Current.CancellationToken`) is in `NoWarn` in all five projects.

**v3 RANDOMISES test order on every run**, so a test leaking state into whichever test follows fails
(or hangs) at random. The run header prints the seed, and running the test executable directly
replays that order and names a hang:
`<part>/tests/<project>/bin/Release/net10.0/<project>.exe :N -reporter verbose -longRunning 30`.

**A test PROCESS that dies is `[FATAL ERROR] Xunit.Sdk.TestPipelineException`, and its project still says "Passed!"**,
counting only the tests that ran; `dotnet test` exits 1 (v3 runs each assembly as a child process). Windows' Application
log names the cause (".NET Runtime", event 1023). **Since 2026-11-02 this machine's .NET 10.0.14 processes die now and
then with an internal error, 0x80131506** - the test processes of every project and the compiler server (VBCSCompiler)
alike, so no test's doing: a garbage collection finding its heap damaged (a dump of one that hung instead: a GC thread
looping in `plan_phase`/`find_next_marked`, the frames of dotnet/runtime#122528, whose reporter traced it to faulty RAM).
**On .NET 10.0.15 (2026-11-18) the same comes as event 1026, an access violation (c0000005) inside coreclr.dll** - the
runtime walking the stack to handle an ordinary exception - in both UI projects, in unrelated tests, at one offset.
Run the suite again; the Stop hook says so when it sees one.

**Performance, measured - keep all four:** every `ExcelPackage` is made by CRT.Data's
`EpplusLicense.NewPackage`/`OpenPackage`, which turn off EPPlus's forced GC on dispose (it was ~85 %
of a 10-minute suite, and cost CRT on the UI thread per board read) - `EpplusPackagesTests` fails on
`new ExcelPackage(` elsewhere in `src/`. A test that WRITES a board workbook as set-up goes through
`CachedWorkbooks.Write` (saves under test stay real; `CachedWorkbooksTests` holds the key complete).
**Every test project runs with `TieredPGO` off and the server garbage collector** (their csproj; owner request,
2026-11-07: "please optimize this" - the app tests 6 min 5 s, then 3 min 58 s): a short test process never earns back
tiered PGO's instrumented code (a headless UI class 43 s -> 33 s), and the server collector collects on every core
(-> 29 s); CRT itself keeps the defaults. Measured again with the five projects side by side (2026-11-08): the
workstation collector 176-188 s against 161 s, and **never cap the server collector's heaps** - `GCHeapCount=2` was
faster and crashed or hung the runtime in 3 of 6 runs (see the dying processes above). **A sequential chip's every-order check follows each (state, events done)
once** (`IcTestCatalogueShippedDataTests.EveryOrder` - after any set of a vector's pin changes the socket is the same
whatever their order, so the state alone tells two orders apart; 8! orders replayed one by one took the 74LS373 eleven
seconds), and the simulated chip finds a pin by name in a table and works out a good chip's response once. Windows a
test leaves open were measured too: closing them all saved nothing. For the next slowdown, measure before guessing: run a class alone against its time in the full run,
or take a sampled trace (`dotnet-trace collect --profile dotnet-common,dotnet-sampled-thread-time --
<absolute path to the test exe>`) and count busy samples per method.

**Tests are part of the change, not a follow-up. These rules are not optional** (they are cited by
number elsewhere - keep the numbers):

1. **ALWAYS write tests for logic you add.** Any new function that parses, maps, validates,
   compares, or does geometry/maths arrives *with* its tests in the same change - never "tests can
   come later". If it is pure, it goes in `Handlers/` (see `Handlers/Geometry/` for logic pulled out
   of a tab) and it gets a test file. Do not ask whether to add tests; add them.
2. **ALWAYS update the existing tests when you change covered behaviour.** If you touch a class that
   has tests, updating them is part of that same change. Never leave a red suite, never defer the
   update, and never delete a test to make a change pass.
3. **ALWAYS run `dotnet test Classic-Repair-Toolbox.slnx` before reporting any code change as done.**
   "It compiles" is not a completed change. Report the real result, including failures and counts.
   **This rule is machine-enforced:** the `Stop` hook in [settings.json](settings.json) runs
   [hooks/require-green-tests.sh](hooks/require-green-tests.sh) when you try to end a turn, and a
   red suite blocks the handover with the failing tests fed back to you. It builds Release and only
   fires when `.cs`, `.csproj`, `.axaml` or `.slnx` files changed. GitHub runs the suite again on
   every push ([.github/workflows/build-and-unittest.yml](../.github/workflows/build-and-unittest.yml)),
   and a red suite blocks releases too.
4. **A failing test is a question, not an obstacle.** Decide whether the behaviour change was intended.
   If it was, update the expectation and say so explicitly in your summary. If it wasn't, fix the code.
   Never edit an assertion just to get to green, and never weaken one (e.g. loosening a tolerance or
   dropping a case) to avoid understanding a failure.
5. **When you fix a bug, first add the test that fails because of it.** Then fix the code and show
   the test going green. That test is the thing that stops the bug coming back.
6. **Never write a test that needs hardware, a network call, a display, or that starts a process.**
   Headless UI tests do not breach this - Avalonia's headless platform needs no display - but they
   must go through `UiTest.Run(...)`. `ExternalTargetLauncher`'s accept path calls `Process.Start`,
   so its tests exercise the private containment predicates by reflection instead. Follow the same
   principle for anything else with real-world side effects. If logic is untestable because it is
   welded to a control, extract the logic (rule 1) rather than giving up on testing it.
7. **These are characterisation tests** - they pin down what the code does today so future changes
   cannot alter it silently. Several encode deliberate quirks (relative-tolerance value matching, "no
   vector grid + a successful summary IS a pass", micro sign vs Greek mu, the dead `region` argument
   in `BoardDataWriter`). Read the comment before assuming a test is wrong.
8. **NEVER hard-code a Windows path in a test** (`@"C:\Drafts\..."`, `"D:\\data"`). GitHub runs the
   suite on Linux, where a backslash is not a separator, so such a test passes here and fails after
   the push. Build paths with `Path.Combine` (from `Path.GetTempPath()` when one must be rooted). A
   literal that is safe on purpose carries a `// windows-path-literal: <why>` comment on its line or
   up to three lines above. **Machine-enforced:** `TestPathLiteralTests` fails on any unexplained one.

**Tests do not read Markdown documents** (owner decision, 2026-10-05: "only code should have test
cases"). The two exceptions the owner kept: `ServerVersionTests` (VERSION.md's newest row equals the
server's version) and `WikiHelpPageNamesTests` (the help buttons' pages exist). The systemd unit is a
shipped file, `server/src/CRT.Server/crt-server.service`, precisely so `ServerExitCodesTests` can read it.

**Writing them:** one test file per class under test, named `<ClassName>Tests.cs`. Give each test a
sentence-shaped name saying what must hold (`A_faulty_chip_fails_and_names_the_failing_pin`), and put
a comment above anything non-obvious explaining *why* it matters. Use `TempWorkspace` for filesystem
work. Cover the failure and edge cases, not just the happy path: blank input, malformed contributed
data, wrong region, wrong board side, locale-specific number formats.

**No case lists before the code** (owner decision, 2026-10-03). Do not send numbered lists of test
cases to confirm before writing code. Implement the code and its tests in one go, and ASK when
something is genuinely the project owner's to decide - a few pointed questions, with the answer you
would propose.

**Coverage**: no percentage is recorded here on purpose. CI computes it on every push and renders the
merged total into the job summary ([coverage-summary.sh](../.github/workflows/coverage-summary.sh)) -
reported, never enforced. Locally: `dotnet test Classic-Repair-Toolbox.slnx --collect:"XPlat Code
Coverage"` writes ONE report per test project; merge them with ReportGenerator before reading a
total, and always quote the denominator and the build configuration.

### `Handlers/Geometry/` and the other extractions - pure logic out of the UI

**When you add pure logic to a tab, put it in `Handlers/` instead** - `Handlers/Geometry/` for maths
and geometry, otherwise the `Handlers/` folder for its area. Those classes may use Avalonia's
`Point`/`Rect`/`Matrix` value types but never touch a control, so they test with no display.
`public` and `internal` are both fine (tests reach `internal` through `InternalsVisibleTo`); do not
widen a type for consistency's sake. **Before writing a helper in a tab, grep `Handlers/` for it** -
several duplicates arose from re-implementing helpers that already existed.

The sweep is done: what remains in `Tabs/` and `Main/` was checked and is genuinely UI-bound, so do
not go looking for more to extract there. Two traps worth knowing in extracted code:

- **KiCad calibration (`KiCadCalibrationGeometry`): mirroring is not a flag - it IS the edge
  ordering** (a horizontally flipped board is `Left > Right`). That is why the box is four doubles,
  not a `Rect` (which would normalise the flip away), why arithmetic that needs ascending edges goes
  through `WithNormalisedEdges`, and why `ApplyDrag` does not stop an edge crossing its opposite.
  `RemapDragModeForFlip` is asserted entry by entry, plus the involution property.
- **Label editor snapping (`LabelEditorSnapGeometry`)** takes a `LabelEditorSnapContext` built at the
  call site (`TabSchematics.LabelEditor.Snap.cs`) - resolve UI reads to plain values and hand them
  over, the pattern to copy. The drag mode comes from that context and nowhere else.

### Test seams - use these, do not work around them

- `UserSettings.LoadFrom(path)` - tests point it at a temp file. **Never call `UserSettings.Load()`.**
  `LoadFrom` on a MISSING file keeps the previous settings, so write `{}` first when a test needs a
  clean slate. **The settings file is written a moment AFTER a change, off the UI thread** (`UserSettings.Save` ->
  `DeferredTextFile`, `AppConfig.SettingsWriteDelay`; 2026-11-16, performance walkthrough - a board switch wrote it whole
  one to four times on the UI thread): **a test reading the file calls `UserSettings.Flush()` first**. Every way out
  flushes (Program.Main, ProcessExit, the fatal crash handlers, the update's restart) and so does `LoadFrom`; a new way
  out of the process flushes too. A text the same as the one written last is not written.
- `DataManager.LoadFrom(dataRoot, workbookName)` - **never call `DataManager.InitializeAsync()`.**
- `Logger` writes nothing until `Logger.Initialize()` - **never call it from a test.** A test about the LEVEL a line is
  logged at reads it through `LoggedLines.Watch()` (CRT.App.Tests; `Logger.SeenForTests`), in a `using`.
- `WorklogManager.LoadFrom(root)` - **never call `WorklogManager.Load()`.** `TabWorkbooks.BoardKeyOverrideForTests`
  and `CurrentBoardDataOverrideForTests` stand in for `Main`.
- `ReviewSessionStore.InitialiseAt(path)` - **never call `ReviewSessionStore.Initialise()`** (it
  resolves the real file, which may hold a live maintainer token); point it back at nothing
  (`InitialiseAt(string.Empty)`) when done. Its tests share the `"ReviewSessionStore"` collection.
- **`Main` counts no board view until `StartAsync` has run** (`StartCountingBoardViews`), so a test loading real
  published boards through `Main` sends nothing to the live service - the view timers outlive the window on the
  tests' shared dispatcher. Never open that gate anywhere else; `MainBoardSwitchTests` asserts it stays shut.
- `TabMaintainer.UseRememberedChoices(...)`, `UseRememberedSelections(...)`, `UseTabBadge(...)` - how
  `Main` hands the Maintainer tab its settings; a tab a test builds never touches `UserSettings`.

Tests that mutate shared statics live in their collections - `"UserSettings"`, `"DataManager"`,
`"BoardData"` (`BoardDataReader`'s static cache), `"ReviewSessionStore"`, `"HeadlessUi"`. **Any new
test class touching one of these statics must join its collection.** Collections do NOT run in
parallel with each other (`xunit.runner.json`, `"parallelizeTestCollections": false`, in every project) - keep that,
it removed a whole class of race. It costs nothing measurable since the projects run side by side (2026-11-08): the two
UI projects decide the wall clock, and CRT.App.Tests and CRT.Data.Tests finish under them. **The projects share no
static - each is a process - but they share the DISK**: a test writes only under its own `TempWorkspace` (or a folder
of `Path.GetTempPath()` with a GUID in its name), never a fixed path another project's test could be writing at the
same moment.

### Headless UI tests

`desktop/tests/CRT.App.UiTests/` and `desktop/tests/CRT.App.ContributeUiTests/` build the tabs, windows and `Main` itself through
Avalonia's headless platform - no display, so they run on CI. `TestAppBuilder.cs` (in `CRT.App.UiTests/Shared/`, as
`UiTest.cs`) is a `CRT.App` subclass whose
`OnFrameworkInitializationCompleted` is deliberately empty; `UiTest.cs` runs a body on the UI thread.
**Anything touching a control must go through `UiTest.Run(...)`/`RunAsync(...)`.**

- **`UiTest.RunAsync` hands the test back OFF the dispatcher thread, explicitly**
  (`ContinueWith(..., TaskScheduler.Default)`). A plain `await` continued on the dispatcher thread, and
  the next synchronous `UiTest.Run` then queued its body to the thread it was blocking - the whole run
  hung. `UiTestTests` pins it. Do not "simplify" it.
- **The Application is built ONCE per assembly** (`AvaloniaTestIsolationLevel.PerAssembly`). The
  default `PerTest` rebuild threw intermittently before a test's body ran; `PerAssembly` made it much
  rarer but not gone - an empty "Error Message" on a headless UI test is that; re-run with
  `--logger trx` to confirm. **Its condition: no test may mutate the shared `Application`** - no
  `RequestedThemeVariant` assignment, no `Styles.Add`; read theme resources with an explicit variant.
  `UiTest.Run` fails a body that changes the theme; a control that applies a theme takes a seam
  (`Main.ApplyThemeOverrideForTests`).
- **Do NOT add `Avalonia.Headless.XUnit`** to get `[AvaloniaFact]` - its adapter is built against an
  older xunit v3 extensibility API, untried against the 4.x this suite runs. `UiTest` drives the same
  session API directly.
- **A seam handing out the task a handler ALSO awaits does not wait for the handler** (2026-11-01: three tests failed at
  random, under load). `LastModelSaveForTests` and the like are the inner save: already done, the
  test's `await` carries on before the handler's continuation - posted to the dispatcher, perhaps not yet - has run, and
  `RunJobs` does not close that gap. Poll for what the continuation does. **And a seam never reads a field that holds work
  only WHILE it runs** (CI, 2026-11-30: `SaveInFlightForTests`, deleted since): pool work can finish before the UI thread
  reaches its `await`, the whole operation then ends inside the very call that started it, the field is let go of again, and
  the test awaited null. A seam that starts work RETURNS what it started, its handler's ending included
  (`BoardTableEditor.SaveIfDueForTests`). Both failures came only on CI's 4-vCPU runner with five test processes and
  coverage - this machine is fast enough to hide them.
- **THE FLAKE HUNT FINDS WHAT ONLY CI MEETS** (owner question, 2026-11-30: "this is happening quite frequently recently ... Can
  it be fixed for good"): [tools/flake-hunt.ps1](../tools/flake-hunt.ps1) runs the five built test executables at once, as CI
  does, pinned to two cores, round after round (eight to ten minutes a round since 2026-12-11; build first, build nothing while it runs). Its first
  two rounds found what CI had not yet: the column showing "Board status" while "UI" or "Table" opened, a test failing one time in
  two. **A test that HANGS is named on both sides** (2026-12-06: CI stood still for 20 minutes in the Contribute UI tests and its
  log named nothing - VSTest prints a test once it has finished): the hunt runs each runner with `-longRunning 60` and ends a round
  after `-MinutesPerRound` (20), listing what was reported as long running; CI's `dotnet test` has `--blame-hang-timeout 5m
  --blame-hang-dump-type full`, which ends the test processes and prints "The test running when the crash occurred:" with its name
  (`none` ended the test host alone, and xunit's own process kept `dotnet test` waiting), and the step a `timeout-minutes`; the step
  after it, "Where a hung test stood" (2026-12-27), prints each thread's stack and every unfinished `await` from that dump. **Run it after writing or changing a UI test that waits
  for anything, and whenever CI fails a test this machine passes** - **ONE ROUND, ONCE A TASK, AT ITS END** (owner request,
  2026-12-11: "the testing process lately has taking incredible more time"; two rounds after every set of fixes cost some 50 minutes
  that day - `-Rounds 1` is the script's default since), once the full suite is green; what it names is fixed and the suite run again,
  the hunt not -
  and fix what it names to wait for what it means, checking the state at every step if the state must hold throughout
  (`MainContributeListsTests.UI_and_Table_keep_the_entry_shown`), never with a longer pause. Never prove "off this thread" by comparing thread ids
  (a pool thread free at its await runs the work itself - 7,258 of 20,000 when measured), and wait for a background read
  before deleting its file (Windows refuses). **A wait that gives up says so** (the tabs' `Until` asserts): half a second and
  silence failed later as something else. **A sentence a window says for a moment only is checked in a record of what it said**
  (`BaselineCaptureWindow.RunSaidLogForTests`, the tests' `HasSaid`; the flake hunt, 2026-12-11: a round's "touch the same pin
  again" goes as soon as the probe still on the pin is felt again, and waited for as what the window says NOW it was missed under
  load), **and a point on a control just shown is read once it is laid out** (`ComponentInfoWindowReplayTests.Wheel` - read before,
  the replay's screen had no size yet and the wheel missed it).
- **Know what these catch.** The XAML compiler already fails on a renamed `x:Name` and a broken
  `avares://` path, while a missing `StaticResource` is silently tolerated at runtime - so construction
  tests guard constructor logic, not markup. Prefer interaction tests that assert observable state
  (`HeadlessWindowExtensions`: `MouseDown`, `KeyPress`, `MouseWheel`); a test reading drawn colours
  needs a SHOWN window.
- **A `TextBlock` with mixed runs has `Text == null`** and its content in `Inlines` - a test reading
  only `Text` sees it as blank.

**Deliberately not covered**: rendering and layout correctness (verified by running the app); I/O
boundaries (`OnlineServices`' network half, `UpdateService`, `ScopeScpiClient`, `MiniproProcessRunner`,
`DataManager`'s sync half, the `MySql*` stores) - test the abstraction below each. Two halves ARE
covered because they are trust boundaries: `OnlineServices`' manifest-validation predicates (by
reflection) and `UpdateChannelFilter` (which release stages a user opted into).

## Code layout conventions

- **No MVVM.** UI logic lives in `.axaml.cs` code-behind.
- **Large controls are split into partial-class files** named `<Class>.<Area>.cs`; keep any one file
  under ~1,500 lines. **Every partial file opens with a header comment** saying what it owns, and the
  `.axaml.cs` part carries the file map for the whole class - update it when you add or move a part.
  **Fields are declared in the part that owns them.**
- **Pure logic does not belong in a tab** - see `Handlers/Geometry/` above.
- **`Controls/` holds the controls more than one tab or window uses** - the table editor
  (`Controls/BoardTable/`), `BusyOverlay`, `ListRowDrag`, `PinoutDrawing`, `ColorDropperButton`. **They touch nothing of CRT's
  orchestration - no `Main`, `DataManager`, `UserSettings` or `Logger`, nor `ExternalTargetLauncher`, which logs**; a
  host hands them what they need (`BoardTableEditor.OpensWikiPage`, set in `App`'s static constructor), and CRT.Data's
  `CrtLog` is their logging seam. `SharedControlsIndependenceTests` enforces it.
  A control used by one tab stays in that tab's folder.
- **A color picker's list has a dropper in it** (owner requests, 2026-11-03, "a general thing": "I really miss the 'color picker'
  option", and then "merge it with the other color panel next to it" - beside the picker, as large as it, it took the slider's room;
  Avalonia's has none - `ColorDropperButton`, `ColorPickerDropper` puts it into every `ColorPicker`'s flyout as its template is
  applied, registered in `App`'s static constructor, no markup at any picker; the "Draw trace" palette, no `ColorPicker`, has its
  own beside its colors; the pure part `ScreenPixels`): pressed, it closes the flyout (a window of its own - `FlyoutToClose`,
  `Anchor`) and a click takes the color under the
  pointer from a picture of CRT's OWN window (`RenderTargetBitmap`, 5 ms for 1920x1080 - no common way to read the rest of the
  screen on the three platforms). Esc, another button or the window losing the front let go. **While it is on the keys are its
  own**: a handler taking a key whatever is handled asks `ColorDropperButton.IsAnyPicking`, or its Esc ends "Draw trace" too.
  **Size an overlay by the window, never `OverlayLayer.Bounds`**: a layer nothing has used yet has no size until laid out.
  **A style for an icon goes by a class of the icon's own,
  never "this control's TextBlocks"**: a tooltip is a child of its control, and read as Font Awesome's symbols.
  **The picker's list is built when it FIRST OPENS** (2026-11-13, measured): Avalonia's template built a whole copy of the
  `ColorView` in every picker's flyout, opened or not, so App.axaml's `ColorPicker` style sets Avalonia's template less that
  copy (12.1.4's, the same in 12.1.6, 12.2.0 and 12.2.1 outside the flyout; compare it with Avalonia's ColorPicker.xaml when Avalonia is updated -
  what changes INSIDE the flyout reaches CRT by itself, as the list is a real `ColorView`) and `ColorPickerDropper` fills the flyout as it opens -
  a `ColorView` with the copy's resources, the dropper under it. `ColorPickerDropper.Of` builds it as opening does.
- **A list in the component pane that can grow long builds only the rows in view** (2026-11-13, measured on the owner's boards:
  "Board: Schematic images" of the Open128-2, 25 cards, 1.9 s -> 0.3 s; U19's "Oscilloscope baseline", 81 rows, 1.9 s -> 0.15 s):
  `Classes="RowsInView"` (CRT's `RowsInViewPanel`, a `VirtualizingStackPanel`, inside the page's own scroll viewer; the "Overview"
  tab's list too). **So a row out of view has no controls**:
  code reaching into a row (`ContainerFromItem`) gets null for one, and a test reaching a row's controls brings it into view first.
  Rows are views of their row objects - bindings only, never state wired up in code - as a row made again shows another item.
  **`RowsInViewPanel` does what Avalonia 12.1.6's panel does not for rows typed in - nor 12.2.0's, the same panel** (code reviews, 2026-11-13 and 2026-11-14,
  read from Avalonia's source): the row with the keyboard stays made as it scrolls away, and is brought into view before the focus
  moves inside it (Avalonia let go of it the moment its TabOnceActiveElement moved to the next box); **and Tab goes by ROW NUMBER**
  (`ICustomKeyboardNavigation`): Avalonia tabs in the order of the panel's children, and a row made again is added at their end, so
  scrolled down and back up Tab went from row 19 to row 18. A new list of editors that makes only the rows in view uses it - an
  `ItemsControl` with the class, never a `VirtualizingStackPanel` of its own ("Other nets" was one, and lost the box typed in).
  **A column the rows share (`SharedSizeGroup`) that a row's words widen is sized by a `ColumnSizer` in its heading** - an invisible
  list of everything any row can show there ("Applies to"'s choices, the pins' nets), filled in code: a shared Auto column counts
  only the rows made, and widened and narrowed as the page scrolled.
  "KiCad: Files" draws each list's badges itself (`BadgeCloud`, `BadgeCloudGeometry` - one control for ~1,150 badges on the
  Open128-2, 0.39 s -> 0.11 s), its tests reading `BadgesForTests`, never a Border per badge.
- **A list scrolled to a row after its rows changed goes through `ListScrolling.ToRow`** (2026-11-24, measured on Avalonia
  12.1.6 and 12.2.0 alike): a ListBox's `VirtualizingStackPanel` cannot scroll to a row put in since the last layout pass - the
  row is built and let go of again, and nothing moves - so it lays the list out first, and it leaves a HIDDEN list alone, as
  12.2.0 keeps a scroll asked of one and does it once the list is shown (the far-left lists, each put where the other stood).
  **A test's ListBox standing in for one of CRT's carries CRT's `AutoScrollToSelectedItem`**: with Avalonia's default (on)
  the list scrolled ITSELF one turn later on 12.1.6, and "Unticking the box ... comes back to the component once" passed from
  2026-11-04 while the tab's own scroll never got there; 12.2.0's auto-scroll no longer reaches a row put in above it.
- **A `PastingFromClipboard` handler reads the clipboard the event names** (`PastingFromClipboardEventArgs.Clipboard`, Avalonia
  12.2.0): a middle click on Linux pastes the primary selection and raises it too - the Feedback tab's composer catches only
  the window's own clipboard and leaves the rest to the TextBox (`FeedbackComposer.OnPartPasting`).
- **A button's words in a TextBlock of their own take the presenter's color through the VISUAL tree** -
  `Foreground="{Binding Foreground, RelativeSource={RelativeSource FindAncestor, AncestorType=ContentPresenter, Tree=Visual}}"`,
  never `$parent[ContentPresenter]` (owner report, 2026-12-12: the component info window's "Capture new baseline" was greyed out
  off a pin and looked pressable): `$parent` walks the LOGICAL tree, where the words' parent is the button, so the binding never
  held and App.axaml's style for every TextBlock kept them in the window's text color whatever the button's state.
- **A sentence says its own bold pieces as `<b>...</b>`** (2026-11-03; `BoldRuns.ShowMarked`, the one parser - `Marked`,
  `Plain` for a test) wherever a wording class holds no control: Board status's explanations, the picture tools' help (the keys in
  bold), the KiCad summary. A block showing one has `Text == null` - read it with `BoldRuns.TextOf`.
- **No button label has "..."** (owner rule, 2026-10-03). A button says what it does in plain words,
  whether or not it opens a window. Status lines and placeholders are not buttons. **Machine-checked:**
  `ButtonLabelTests`. A Wiki page naming a button uses the same label.
- **On the Contribute tab every entry that moves up and down stands in a frame of its own** (owner request, 2026-11-08:
  "everything that can be moved up/down must have its own panel with a border"): `Border.MovableRow` around the row of
  every list with a drag handle - a component's files and links, the board's files, links, credits, important signals and
  categories - and `Grid.MovableRowHeadings` on the headings over it, inset by the frame's edge and padding (9px) so they stay
  over their boxes. **Machine-checked:** `ContributeMovableRowsTests` (every `RowDragHandle` in `Tabs/Drafts/*.axaml`).
- **A focus moved by a posted handler asks `IsKeyboardFocusWithin` first** (owner report, 2026-11-08: the component popup's
  "Edit component" needed two clicks): Avalonia's `Button` lets go of its press when it loses the focus, and the popup's
  `Activated` handler - raised by the very press that brought it to the front - moved the focus after the press put it on
  the button. `ComponentInfoWindowTests.Edit_component_clicks_on_the_press_that_brings_the_popup_to_the_front`.
- **Buttons side by side are 6px apart, everywhere** (owner request, 2026-10-30: "the same horizontal
  spacing ... everywhere in UI"): a row's `Spacing`/`ItemSpacing` is 6, a row spaced by margins has a
  right margin of 6, two buttons in a Grid stand either side of a 6px column; code uses
  `Handlers/Theme/ButtonRow.Gap`. A gap that SETS A GROUP APART (the header's "UI" and "Table") is wider on
  purpose. Segmented switches, screen tabs, link buttons and a note box's row of format icons (`FormatTool`) are not such rows. **Machine-checked:**
  `ButtonSpacingTests`.
- **A button's colour says what it does, and only two do** (owner decision, 2026-10-13: "Throw-away
  and danger equals this IndianRed, while Accept/save/update is a green'ish button"). App.axaml's
  `Accept` class (green, `Button_Ok_*`) for a button that goes ahead - saves, submits, sends, adds,
  creates, applies, approves, publishes, installs; `Danger` (IndianRed, `Button_Cancel_*`) for one that
  throws something away or turns it down - deletes, removes, discards, rejects, withdraws, pushes back,
  resets. Everything else is plain (Cancel, Close, Browse, Open, Clear a selection, Sign in/out). The
  colour is the CLASS, never brushes on the button. A card's or a floating button's "stays green under
  the pointer" style names `.Accept` in its selector. **Machine-checked:** `ButtonColourTests` (markup);
  a button labelled in code carries the class and its own test checks it. (The red is a shade deeper than
  IndianRed itself since 2026-11-12, `#BC5454`, and the green `#497F54` - below.)
- **TWO THEMES, LIGHT AND DARK** (owner request, 2026-11-17: "I want to remove the "User preference" option, and only
  support light and dark themes" - its colors, typed into the settings file, went with it: `userThemeColors` and
  `userThemeDefaultsRevision` are taken out of a file still holding them as it loads, `UserSettings.HoldsRetiredSettings`;
  a stored "UserPreference" reads as "Light"). **Picked ONLY by the icon in the window's top right corner**, right of the
  data check's icon, from any tab (`Main.ThemeToggle.cs`): drawn as that icon is and as large, 22 x 22, the moon in the light
  theme and the sun in the dark - what a click switches to, its tooltip saying so - in a color of each theme's own
  (`Main_ThemeIcon_Fg`) (owner requests, 2026-11-17: "same size as the "update data" icon", then of a joined sun | moon
  switch, "I am not satisfied how it looks. Can you try something else"). The "Configuration" tab's "Appearance" and its
  drop-down went the same day (owner request: "you can entirely remove the "Appearance" with the theme"). A test sets
  `Main.ApplyThemeOverrideForTests`.
- **EVERY THEME COLOR READS ON ITS GROUND, IN BOTH THEMES** (owner request, 2026-11-12: "check all colors
  and make sure they have a nice discrete complementary color in a nice visible contrast ratio"): text at WCAG's
  4.5:1, an input's edge or a mark at 3:1, in "Light" and "Dark". **`ThemeContrastTests` lists every
  pair** - a new text color, or one drawn on a new ground, gets its pair there. **A color set in CODE that the theme
  should decide is `ThemeResources.Paint`** (bound, so it follows a theme switch; **let go of with `ThemeResources.Unpaint`,
  never `ClearValue` or an assignment** - in Avalonia 12.1.4 neither ends the binding, and the next theme switch painted it
  again; code review, 2026-11-13) - never a fixed `Brushes.X`, which
  kept IndianRed, SeaGreen and SteelBlue in every theme; **words on a color the theme or the user picks are
  `ThemeResources.TextOn`** (white or black, `RegionColors.ContrastText`'s rule) - the dark theme's worklog colors are
  light enough to read as a pill's text, so their badges write black. **A button keeps its color under the pointer and
  pressed, a shade deeper** (`Button_Hover_Bg`, `Button_Ok_Hover_Bg`, `Button_Cancel_Hover_Bg` and their `_Pressed_`;
  Fluent's look REPLACED the fill - a green button went grey with black words), a Transparent one keeps Fluent's faint
  wash, a toggle and a drop-down button look as a button does (`ButtonStatesTests`). Every input - TextBox, the filter
  and number boxes, `RichNoteTextBox` - has `Form_Bg`, `Form_Fg` and `Form_Border`; every window the `Bg` ground. The
  light theme's accent is CRT's `#2A78D6`, never the one Windows is set to.
- **Everything only the administrator can use carries Font Awesome's padlock** (owner rule,
  2026-10-04): `<TextBlock Classes="AdminLock" Text="&#xf023;" />` right after its name, NO tooltip,
  and the entry hidden from everybody else. Today that is the Maintainer tab's "Management" screen, whose
  TAB carries it - its entries are the administrator's alone, so none has a padlock of its own (owner
  request, 2026-11-07: "no need to have a 'lock' icon on each individual menu item");
  `TabMaintainerModesTests` lists the Account and Management entries by name, so a new entry has to be
  put on one or the other.
- **Shift+Delete cuts in every text box** (owner report, 2026-11-07: it deleted without copying; Avalonia
  12.1.4 lists only Ctrl+X as Cut): `Handlers/Theme/TextEditingKeys.UseShiftDeleteCut`, added to the
  platform's keys once in `App.Initialize` - not on macOS, which has no such key.
- **A note people write at length is a `RichNoteTextBox`** (owner request, 2026-11-07: "a very simple
  WYSIWYG ... Bold, Italic, Underscore, Strikethrough, Bulletlist (nested) ... nor should it feel 'heavy'
  and slow"; `Controls/RichNote/`): a workbook's note, a worklog's description, work done, a comment, a
  photo's or file's comment, a device's description, and a component picture's and baseline's note. It
  IS a TextBox - typing, caret, selection, clipboard and IME are Avalonia's - whose presenter
  (`RichNoteTextPresenter`, `CreateTextLayout` overridden) draws each character's style in the very layout
  the caret is measured against, under Fluent's own template copied whole (`RichNoteTheme.axaml`, with a
  row of five `FormatTool` icon buttons over the text; compare it with Avalonia's TextBox.xaml when
  Avalonia is updated - 12.2.1 changed it not at all, 12.2.0 only the inner buttons' width, which the copy has none of, and its
  `TextPresenter.CreateTextLayout` adds `FontVariations` to the typeface, which CRT sets nowhere, so the
  override still builds it without). **Code reads and writes `Markup`, never `Text`** (the words without their
  formatting), **and trims it with `RichNote.TrimMarkup`, never `Trim()`** (code review, 2026-11-08: a first line's
  indent says whether it is a bullet and how deep - "  - sub" saved trimmed reopened a level up) - where it is saved,
  compared (a component picture's and baseline's note: `ComponentPaneEdits.NormalisedMarkupNote`) and shown alike. **A board
  row's note is marked `[RichNoteMarkup]`, its column a sheet's `NoteColumns`** (owner decision, 2026-11-08: an indent-only
  change "is a change like any other change so it should count"): `BoardDataDiffer.ComparableText` compares it so, the table's
  cells keep and compare it so, and `BoardWorkbookSchemaTests` holds the attribute and the columns together. **What is stored is readable text, CRT.Data's `RichNote`**: `**bold**`, `*italic*`,
  `__underline__`, `~~strike~~`, a line starting "- " a bullet, two spaces a level (at no other indent - one
  space or twelve is the dash it is, `IsBulletIndent`; code review, 2026-11-08), "\" before a mark
  character to keep it - written with the fewest marks, and a note typed before reads as it was typed
  (measured 2026-11-07: none of the 69,839 shipped texts nor the owner's worklogs holds anything read
  otherwise). **A "\" is an escape only where it changes the reading** (`RichNote.IsEscapeAt`; code review,
  2026-11-07: "\\NAS\c64" read as "\NAS\c64", "D:\_old" as "D:_old", and the first edit saved them so) - before a
  star, a doubled "_" or "~", or a run of backslashes ending at one - and Serialize writes by that very rule
  (`NeedsEscape`); **nothing inside a web address is a mark** (`LinkParts`: "...#object.__init__" stays the
  link it is), only marks at its very end may close one opened before it, and a style covers an address whole
  or not at all (`Tidy`). **Line ends are "\n"**: the box sets its `NewLine` (a TextBox's is `Environment.NewLine`,
  "\r\n" on Windows, and every note of two lines was stored with a "\" before each literal star - code review,
  2026-11-07), and a "\r\n" pasted in is written as "\n" (`Tidy`). **Text typed in a PLAIN box is shown through
  `TextLinkRenderer.PlainLinkText`, never `LinkText`** (the "Resources" tab's notes): `LinkText` reads formatting. Every rule of an edit is `RichNoteEditing` (typing takes the style before it on its line;
  Tab/Shift+Tab nest a bullet, Enter continues or ends the list, Backspace at its words takes it away);
  **a change's styles follow from where it BEGAN** (`RichNoteEditing.ChangeOf`; code review, 2026-11-08: compared as text
  alone, "b" typed after a bold "a" in "ab" took the plain "b"'s style) - the selection's start as `Text` changes, which
  Avalonia 12.1.4 sets before it moves the caret, a Backspace noted in `OnKeyDown` as it takes out what stands before;
  the box keeps its OWN undo, as the TextBox's undid the text and left its styles behind. Shown by
  `TextLinkRenderer` (styles merged with links and search marks), the PDF export
  (`ComposeLinkedText`), searched and listed as `RichNote.PlainOf`. **A TextBox lets go of its
  selection as its `CaretIndex` is set** (Avalonia's `OnCaretIndexChanged`) - set the caret first, then
  the selection.
- **EVERYTHING ON EVERY TAB CAN BE REACHED ON CRT'S SMALLEST WINDOW, 800 x 500, AND IN EVERY DIALOG ON A LAPTOP'S
  SCREEN** (owner report, 2026-11-25: on Linux the "Maintainer" tab's "Reset code" lay below the window, "there is no
  possibility for me to scroll down ... it makes the UI useless in these situation"; the search that followed found
  "Feedback", "Oscilloscope", "Add a new board" - 732 high as made - the component list on the far left squeezed to 9 px,
  and the "Contribute" tab's top line at 800 wide). So **what can be taller than the room it gets is in a ScrollViewer**:
  a form centred in a tab stays centred in one (the scroll presenter arranges its content at least as high as the
  viewport - the sign-in, `SignInScroller`); **a page with a part that STRETCHES gets a height of its own**
  (`ScrollingPageGeometry`, the "Feedback" tab's `FitPage`) - inside a ScrollViewer content is measured with no limit, so
  the stretching part would grow with what it holds and stop scrolling in itself, and Avalonia clips a desired size to
  the room offered, so a page cannot be asked its least by measuring it short; **a dialog sized to its content that can
  outgrow a screen uses `ScreenSizedDialog`** (capped at the working area, its form scrolling above a row of buttons - the
  Submit dialog and "Add a new board"); the category lists on the far left take at most half the room they share with
  the component list (`SideListsGeometry`), and "Contribute"'s buttons go under its top line on a narrow tab
  (`TopLineGeometry`). **Machine-checked:** `MainSmallestWindowTests` reads every tab through `ControlsInReach` (a box,
  button, list or tick less than half inside the window with no scroll viewer to bring it in, or squeezed too low to use)
  - at TWICE the narrowest width, as the headless font is twice as wide as a real one and as high. Left as they are on
  purpose: at exactly 800 wide "Contribute"'s columns keep their minimum widths (some 20 px cut at the right) and its
  left column its 120 (the bottom of "Add component" under a 500-high window) - both still clickable.
- **Every tooltip opens at its control's EDGE, never under the pointer** (`Handlers/Theme/ToolTipPlacement`,
  registered in `App`'s static constructor). Avalonia's default could land a tooltip over the pointer,
  and CRT's tooltips are popup windows, so the next click went to the tooltip (Approve needed three
  clicks). **Do not set `ToolTip.Placement="Pointer"` or a positive `VerticalOffset` on a control.**
  `ToolTipPlacementTests` reproduces the lost click.
- **EVERY WARNING AND ERROR REACHES THE SCREEN, NOT THE LOG ALONE** (owner request, 2026-11-07: "I think we must show
  every ERROR and WARNING in here in the UI"; "implement what you believe is the most optimal solution as seen from a user
  perspective"). Logger hands every WARN and CRIT line to `ProblemsLog` (the run's, `Current`; only once `Logger.Initialize`
  ran, so a test fills nothing). **A CRIT line is an ERROR, which Main's "Something went wrong" card says at once**
  (`Main.Problems.cs` - in plain words, `ProblemsLog.ReadableOf`: the first line, no exception type names; how many since it
  was closed; until closed), **unless the place it happened says it itself: `Logger.Critical(message, alreadyShown: true)`**
  (the data check's manifest, the update install, the Submit dialog's outcomes) - so a new failure a person must know is
  logged CRIT, and one a person needs to do nothing about WARN, which is only listed (`AtomicJsonFile.Write(...,
  needsNothingDone: true)` for a rebuildable cache). **CRT.Data's `CrtLog.Critical` raises the card too** (through
  `AppLoggerAdapter`), so a class moved there keeps the level it had - KiCad files that cannot be read are WARN (code
  review, 2026-11-08: CRIT since the loader moved, for data nobody at the keyboard could mend). **A file read again at every refresh is said ONCE per state of the
  file** (`UnreadableFiles.Report` - a damaged workbook, worklog or device; code review, 2026-11-07: logged at every read, the
  card came back as soon as it was closed; CRT.Data's since 2026-11-08, so a damaged board file too - `BoardDataReader`,
  `BoardFiles`). A test of CRT.App.Tests watching the lines logged (`LoggedLines`) sees CRT.Data's at CRT's own levels. Errors logged before the window was there are said as it opens, **taken with what
  comes after in ONE step** (`ProblemsLog.Watch` - listening, then reading, counted an error logged in between twice).
  **"Show errors and warnings" is the FIRST of the "Configuration" tab's buttons, with a badge per kind while the run has any** - errors
  in the danger color, warnings in the warning color (owner request, 2026-11-09; `TabConfiguration.WatchProblems`, from `Main.WatchProblems`
  - NavBadge's "error" and "warning"); none of the buttons there has a tooltip (owner request, same day).
  **"Errors and warnings"** (`ProblemsWindow`, from the card's "Show details" and the
  "Configuration" tab's "Show errors and warnings") lists them newest first, with "Copy all" for the "Feedback" tab. **A fatal
  crash is said at the NEXT launch, once** ("CRT closed unexpectedly" - `CrashReports.LatestFatal` over the crash file,
  `UserSettings.LastCrashReportSaid`), its report listed - **and never with nothing stored**: the crash file is never emptied,
  so the first launch of a CRT that keeps the setting stores its own time and says nothing (code review, 2026-11-07: it said
  September's crash as "the last time it ran"). **The data check never says "up to date" over files it could not
  download** (`DataCheckNotice.After(..., failedCount)`, counted by `OnlineServices.FailedDownloads` across the check - **the
  launch check's from the splash on**, `DataManager.FailedDownloadsAtLaunch`, as the main file and the board files sync there).
- **Main's notices FLOAT over the tabs' bottom-right corner, never in a row of their own** (owner
  report, 2026-10-11; `NoticeStack` in Main.axaml, `Main.Notices.cs`). As rows above the tabs, every
  notice that came or went moved the window, and RESIZED the schematic, which is fitted to its
  container. The right panel has two rows, worklog bar and tabs (`MainWindowTests` holds the tabs still
  while each card comes and goes). A new notice is a card of its OWN in the stack (no more sharing
  one card's text between flows), added to `NoticeNames` and to the demo (`--demo-notices`; its test
  fails on a card it never shows). **A card stays when there is something to do or somebody asked,
  and otherwise goes by itself** (`HideNoticeLater`): the data check's "all up to date" goes, its
  "please refresh board" stays (`DataCheckNotice`). Two exceptions, for the same reasons: "your settings could
  not be read" (2026-10-13) and "the list of what you have sent could not be read" (2026-11-02) stay until
  closed (`Main.SettingsNotice.cs` says why). The launch check MUST say something - silence
  was reported as a bug. The stack is at most half the tabs' width (`NoticeStackGeometry`), and a
  card that has just appeared lets clicks through for half a second, the tooltip lesson again.
  **The data check's card says the file downloaded on a line of its own, never wrapped**
  (`PathSegmentEllipsis` - the middle folders go, never the file name), **and keeps its widest for
  `Main.DataCheckWidthHeldFor` (3 s) after it last grew** (owner report, 2026-11-01: it flickered as
  every file's path made it shrink and grow; `WireDataCheckWidthHold`, the notices' own timers).
- **Every wait the user watches runs under `BusyOverlay`** (owner decision, 2026-09-28). One per
  window, the last child of its root Grid (`Main`, and each dialog that waits); the Maintainer tab
  has none of its own. Find it with `BusyOverlay.For`/`RunAsync(this, ...)`. It blocks clicks AND
  keys, dims after 300 ms, and gives up after `WaitLimit.Maximum` (2 minutes) **with nothing
  happening** - `WaitContext.Report` restarts the clock. **A timeout is never "it failed"**: a call
  that changed something on the server looks again and says what it found (`WaitWording.AfterTimeout`;
  `ServerWait` turns it into `ReviewApiFailure.TimedOut`); local work uses `RunLocalAsync`. Several
  steps are one wait through `HoldAsync`. `BusyOverlayHostsTests` guards the hosts. **Not under it**:
  background work nobody pressed for, board switching, the Submit dialog's upload (own progress), the
  MiniPro test, the scope's live output, the synchronous table LOAD, and a draft saving itself (the
  Drafts table's session, a second after a change). Waiting for that save because the contributor
  pressed something - closing the table, submitting, quitting - IS under it (`TabDrafts.SaveTableNowAsync`).
- **EVERY TAB BUT "Resources", "About" AND "Maintainer" has an INTRODUCTION TOUR, the first time it is shown** (owner
  request, 2026-11-11: "I do not like Wiki documentation (too much to read), nor creating YouTube videos ... the tool itself
  provide basic introduction per tab"; decisions: "Everyone should see it", "this is a view-demo only"; "Schematics",
  "Contribute" and "Workbooks" first, the rest the same day - "OK, now do the rest" - and 2026-11-12: "no need to have an
  introduction for the "About" and "Resources" tabs", the Maintainer tab "much more limited and specialized";
  `Main.Tours.cs`, `Main/TourOverlay`, every step `Handlers/Tours/TourCatalogue`): the window dimmed but for an amber
  frame round what a step is about, a card beside it, nothing under it clickable. **A new tab gets a tour or goes on the
  list of tabs without** (`MainToursTests.Every_tab_of_the_window_has_a_tour_or_is_left_without_on_purpose`,
  `Main.TourTabItems`, `TabItemsWithoutTour`), and the first introduction taken ends on a card saying the other tabs have
  one, framing them (`OtherToursCard`, only while no other tour has been seen). **A tour grows with CRT, and a change
  to a tab's UI is checked against its tour in the same change**: each step carries the RELEASE version it came with
  (`Since`; `TourCatalogueTests`), CRT remembers per tab the newest version seen (`UserSettings.IntroductionToursSeen`),
  and somebody who saw an older one gets "Tour of what's new" - every step newer than it, of EVERY version skipped, in the
  tab's order (`TourPlan`). So: a feature worth showing gets a step with the version it ships in (`InIntroduction: false`
  when it is for those who update only - a first look stays at most seven steps of its own, `TourCatalogueTests` - the "Schematics" tour nine since 2026-11-17, a step per panel (owner request: "each of the 3 panels ... individually mentioned in the standard introduction") - the first introduction taken ends on one card
  more, on the other tabs, which is no step of the tab); a step about something that CHANGED gets
  the new version, so it counts as new again; a step about something gone goes. A step names its controls by x:Name
  ("Tab/Name" inside a tab) - `MainToursTests` fails on a name the window no longer has; one not on screen as the tour
  starts is left out of that showing, a paragraph about a control not on screen too (`TourPart.Shows`) - **and what a
  showing left out, or said only in part, is remembered by its headline and comes back WHOLE the first time the tab is
  shown with all of it on screen** (`UserSettings.IntroductionTourStepsLeftOut`, `TourPlan.LeftOutBefore`, the kind
  `LeftOut`; code review, 2026-11-12: "Export to PDF" never reached a new user with no workbook). So no two steps of a
  tour share a headline (`TourCatalogueTests`). A tour waits while a tool of the schematic image is on (a picture tool,
  a worklog's area, "Draw trace"). A step may set the window up for itself (`TourStage` - the "Schematics" tour's
  panels shown expanded, owner request 2026-11-11), put back however the step is left and NEVER stored (the panels'
  "...PanelExpanded" settings are not written). A step's body may mark bold pieces `<b>...</b>`. "Take the introduction tours again" (the "Configuration" tab) forgets them all
  **and leaves that tab shown** - the next tab picked starts its tour (owner request, 2026-11-14; the "Schematics" tab was
  shown until then) - **a window saying so, "OK" its one button** (owner request, 2026-11-15; `ToursAgainWindow`, words
  `TourWording.ToursAgainTitle`/`ToursAgainBody`, `Main.ToursAgainWindowOverrideForTests` in a test). **"Skip tour" (or Escape) skips EVERY tab's tour** (owner request, 2026-11-14: "skip the tour entirely, and
  not continue for other tabs"; `Main.SkipEveryOtherTour` - each remembered as seen at the version it would show).
  Tours start only once `StartAsync` ran (`LetToursStartForTests` in a test), so no other test of `Main` meets one.
  **Kept in step with the UI two ways, as the Wiki is** (owner question, 2026-11-12: "Isn't Wiki a hook that never can be
  forgotten/missed, and should this also then be?"): **every bold name in a tour is the text of a control** of CRT's
  window, the worklog editor or "Errors and warnings" (`TourLabelsTests` - a button renamed fails it; keys and typed
  examples are its `NoControls` list), and the `Stop` hook [hooks/remind-tours.sh](hooks/remind-tours.sh) names the tours
  whose tab's code changed while THEIR part of `TourCatalogue.cs` did not - per tour, as the Wiki's goes per page - and it
  WARNS, as the Wiki's does. A tab given a tour goes in its `MAP`.
- **A picture is moved ONE way everywhere, the Schematics tab's** (owner request, 2026-11-06: "I do think we need to unify
  how pan works, and then have the same pan functionality as present in the 'Schematics' tab"; `Handlers/Geometry/PanGesture`):
  a drag with the RIGHT or the MIDDLE button pans, the wheel zooms at the pointer (a sideways scroll, no vertical delta,
  zooms nothing - `ViewportMath.ComputeWheelZoomFactor`; code review, 2026-12-07: it shrank the picture a step per event),
  and the left button is left to what it does
  there - the Schematics tab in all its tools (aligning KiCad data and marking components were its `TryBeginPan` already), the
  component popup's picture (the right button alone until then), the Contribute tab's previews of the schematic images
  (`PicturePreview`, a left drag until then - Ctrl+wheel still zooms, the wheel scrolling the cards) and the photo viewer
  (`PhotoZoomView`). A new picture that pans asks `PanGesture.IsPanPress`, and its tip says `PanGesture.Hint`.
- **User-visible punctuation is plain ASCII** (hyphens, straight quotes) unless an app label already
  has a character such as "·".
- **A tab, a menu or a button named in the UI is in quotes** (owner request, 2026-11-01: "when there is a reference to a
  tab, a menu or a button then it must be encapsulated with """): `the "Schematics" tab`, `under "Schematic images"`, `press
  "Align KiCad data"`, `"Undo" takes it back` - sentences, tooltips, a label's own words (`Enable "Workbooks" tab`) and the
  server's. A name that only opens a heading or a title ("Align KiCad data on [Top]") is the label itself. **Machine-checked:**
  `UiReferenceQuotingTests` (every tab, and a list of names that cannot be anything else, a sentence carried over to the next
  line read as one); a word that is also plain English
  ("the board's KiCad data", "Try again in a moment") is left to whoever writes it. **The introduction tours are the
  exception: they name a tab, a button, a panel or a key in BOLD, never in quotes** (owner request, 2026-11-11: "in all
  introductions, then try and use bold instead of encapsulating in """; `<b>Contribute</b> tab` - the test takes a bold
  name as marked, and `TourCatalogueTests` refuses a quote in a tour).
- **User-visible text says "color", never "colour"** (owner request, repeated 2026-10-30: "always use the
  American 'color' spelling") - in the app, the undo steps' names and the Wiki alike. Code comments and
  stored names (`PictureColours`, `traceHighlightColor`) are not text anybody reads. **Machine-checked:**
  `AmericanSpellingTests` (string literals in `src/`, and the markup's text attributes); grep the Wiki
  by hand.
- **"Select" or "Check", NEVER "tick", in every word a person reads** (owner request, 2026-11-20: "Never use this term "tick" and
  instead use "Select" or "Check" depending on the situation. Do that always, and check everywhere if there are other places this
  is mentioned"): "check"/"uncheck"/"checked" for a checkbox, "select" for what is picked from a list ("Select the pins to
  capture") - the app, the tours, the server's mails and the Wiki. Code names and comments are not read by anybody.
  **Machine-checked:** `CheckNotTickTests` (every string literal in `src/` and the markup's text, as `AmericanSpellingTests`
  holds "colour" - an interpolation hole is part of the literal, though a name right after its "{" or after a dot is code and left
  alone, so `{ticked}` passes and `{flag ? "ticked" : ""}` fails); grep the Wiki by hand. CHANGELOG.md is the owner's.
- **A component, a trace or a net is HIGHLIGHTED in every word a person reads, never "lit up" or "lights up"** (owner
  request, 2026-11-11: "Please always use the term "highlight" for it") - the app, the tours and the Wiki; "can NOT be
  highlighted" where a heading said "will NOT light up". Code comments and names (`LitColor`, "Lit" classes) are not
  read by anybody. `TourCatalogueTests` holds the tours to it; grep the rest by hand.
- **The board's pictures are "schematic images" in every word a person reads** (owner request, 2026-11-11: "Always
  refer to the 'picture' in the 'Schematics' tab as a 'schematic image'"): the Schematics tab and its tips, the picture
  tools' bar, the Contribute tab's cards of "Board: Schematic images" and the board status about them, the Workbooks
  tab's board pane, warnings the "Errors and warnings" window lists, the tours and the Wiki. **A component's pictures
  stay pictures** (its "Pictures" page, the popup's), as do a worklog's or a device's photos, the "Feedback" tab's
  pictures and the scope's screen picture - and the photo viewer's pan tip (`PanGesture.Hint`; the Schematics tab's is
  `SchematicImageHint`). Code names (`PictureToolWording`, `PicturePreview`, `PaneBoardPart.Pictures`) are read by
  nobody and stay. `TourCatalogueTests` and `PanGestureTests` hold the tour and the tip to it; grep the rest by hand.
- Biggest files, for context budgeting: `Tabs/Schematics/ComponentInfoWindow.axaml.cs`, `Handlers/Data/UserSettings.cs`,
  `Handlers/Data/WorklogManager.cs`, `Tabs/Schematics/TabSchematics.Worklog.cs`,
  `Handlers/Data/DataManager.cs` (~1,700-2,200 lines each). Read the part you need.

## Architecture

### Bootstrap (`Main/`)

- `Main/Program.cs` - entry point; initialises Velopack, then Avalonia - with room on the graphics card for a large
  schematic image (`SkiaOptionsForCrt`, `AppConfig.GpuPictureBytes`; Avalonia's own is some 28 MB, one image about 50 MB
  decoded) - and writes the settings and the log still waiting as it ends.
- `Main/App.axaml.cs` - holds `AppConfig`, nearly every tunable value (file/folder names, URLs,
  timeouts, zoom limits, version helpers, the Wiki page names). **Check here before hardcoding a
  constant.** `App` wires theme application, global exception logging and the startup sequence:
  `Splash` -> `DataManager.InitializeAsync` -> `Main` -> fire-and-forget check-in. **The splash stays until
  the first board is drawn** (owner report, 2026-11-09: "a couple of seconds ... I see an empty UI";
  `Main.FirstBoard.cs`, `Main.WaitForFirstBoardAsync`, at most `AppConfig.SplashWaitsForFirstBoardAtMost`):
  the window is shown only once its lists are filled, its thumbnails placed and its picture read - it
  loads unshown safely, the picture fitted by layout. **Every way a board load ends says so**
  (`FirstBoardDone`) - a new early return in `ReadSelectedBoardAsync` must too, or the splash waits out
  its limit. **`Main.StartAsync` awaits nothing before `PopulateHardwareDropDown`** (2026-11-09: an awaited
  crash-file read there handed the window back to App with empty drop-downs and no board load begun) -
  start such work, and await it after. Thumbnails decode several at once
  (`SchematicThumbnailSet.DecodedAtOnce`; 635 ms one at a time, 276 ms four at once on the C64 250407).
- `Main/Main.axaml.cs` - the main window, the central controller for board selection, schematics,
  and cross-tab state. **Split into partials by area** (`Main.BoardSelection.cs`, `Main.Worklog.cs`,
  `Main.Maintainer.cs`, `Main.SubmissionChecks.cs`, `Main.ModeHint.cs`, ...); its `.axaml.cs` header is
  the file map. It reaches into `TabSchematicsControl` members, so changes there ripple here.

### Tabs (`Tabs/`)

One folder per tab - `About`, `Configuration`, `Drafts` (the Contribute tab), `Feedback`,
`Maintainer`, `Oscilloscope`, `Overview`, `Resources`, `Schematics`, `Workbooks` - each a
`UserControl` with its logic in code-behind. `Worklog/` holds the worklog's dialog windows (the
component editor's window, `Contribute/`, went in CRT 4.0's step 2 - the component pane replaced it).
**Conditional tabs:**
Oscilloscope (`ApplyOscilloscopeTabVisibility`), "Workbooks" (below) with the worklog bar
(`ApplyWorklogBarVisibility`), Maintainer (`EnableMaintainerTab`, off by default). Hiding a selected
tab moves the selection to the first visible one. **Code asks for a tab by its TabItem, never its header**
(`ReferenceEquals(..., this.WorkbooksTabItem)`): "Workbooks" was compared as text in two places, and the tab was
renamed (2026-11-06).

**The "About" tab shows the whole CHANGELOG.md below the credits, drawn as GitHub draws it** (owner request, 2026-11-06;
`TabAbout.Changelog.cs`, the parse `GitHubMarkdown`, the drawing `MarkdownRenderer`, colors `Changelog_*` in both themes):
the file is EMBEDDED by CRT.App.csproj (`CRT.CHANGELOG.md`) - read, never written, so "Hands off CHANGELOG.md" holds - and
so a CRT shows the changelog of its own version. **The tab is one virtualized list** - the page first, then one item per
block, built as it scrolls into view and only once the tab is first shown: drawn at once it was ~1,100 controls and up
to 450 ms of layout at every width change. Links open through `ExternalTargetLauncher`. **A version's heading reads
"Version **3.0.0**, 2026-October-11", only the number bold** (owner request, 2026-11-06; `ChangelogVersionHeadings` rewords
it as it is shown - `MarkdownHeading.BoldAsMarked` - CHANGELOG.md's "# 3.0.0, 2026-October-11" is never touched; any other
heading stays bold as a whole). **Home, End, Page Up and Page Down scroll the tab from wherever the keyboard is**
(owner request, 2026-11-06; `Main.KeyIsForAboutPage` -> `TabAbout.TakeScrollKey`): every click on the tab sends the focus
back to the component filter, so the keys moved its caret; they are the page's unless the focus is in another text box,
an open drop-down or a list on the left. End brings the last block into view first - the list guesses the heights of the
blocks it has not built, and the end worked out from the guess fell short.

#### The Contribute tab (`Tabs/Drafts/`, class `TabDrafts`) - local-first contributing

**One tab replaced the Contribute and Drafts tabs** (CRT 4.0 step 2, 2026-10-25 - the plan: "One tab
instead of Contribute and Drafts"); the class and folder keep the Drafts name. It is ALWAYS on screen,
its title IndianRed while a draft exists (`ContributeTabTitle`/`hasDrafts` in Main.axaml, set by
`Main.ApplyContributeTabState`), and it is about the board shown in CRT: Main hands it every board
it shows (`Main.ShowBoardInContributeTab` -> `TabDrafts.ShowBoard`, `TabDrafts.Workspace.cs`). From
top to bottom: **the tab's top line naming the board shown, "Improve data for the [Commodore 64] hardware and
[250425 (long board)] board.", its two names bold, then what a change does** (owner request, 2026-11-05;
`ContributeBoardParts.TopLine` - so nothing else says "your first change makes your own draft"), beside it "My
drafts" (a drop-down list that SELECTS that board in CRT and goes back to its placeholder), "My submissions",
"Add a new board"; the shown board's draft header, if it has a draft - the row's first line is its
summary, "18 rows changed" and the badges - and **under it ONE row of buttons, the header's toolbar**
(owner request, 2026-10-30: "Saved", Undo and Redo on one line with four buttons under them, "not
aligned or anything"): **"View" and the joined switch "UI" | "Table" on the left** (owner request,
2026-11-04: "as those circles looks just wrong ... as these UI buttons are more important"; `Button.Segment`,
App.axaml's since then, as tall as the buttons beside it), then on the right Undo and Redo, set apart, BEFORE
"Review changes", Submit and "Discard draft" (`HeaderToolbar` - NOT in the
row's template: its DataContext is the draft's row, set by `ShowHeader`, so its buttons are never made
again under a press; the two views show with no draft too, the rest only with one). **A draft saves itself, so "Saved" and "Saving..." are said nowhere** (owner request,
2026-11-04: "this is implied"): only "Could not save - ..." with Try again, at the row's top right, and with nothing to say the row is gone and the buttons move up. **"Review changes" is greyed out with
nothing to review** (`DraftListItem.CanReviewChanges` - the same "has something" Submit asks; owner
request, 2026-10-30). **Over a board with a draft, App.axaml's notice panel says the draft is local**,
seen by nobody until submitted and reviewed (`LocalDraftNotice`, words
`ContributeBoardParts.LocalDraftNotice`; owner request, 2026-10-30). Then a left column, **a tree** (owner decisions,
2026-11-01 and 2026-11-03; "Board contents" until then; every entry `ContributeEntry`, `TabDrafts.Entries.cs`): **"Overview"
first, then "Board" over "Name", "Regions", "KiCad" over "Files" and "Important signals", then "Schematic images",
"Categories", "Files", "Links" and "Credits", then "Components" over "Basics", "Replacement parts", "Pinout", "Pictures",
"Oscilloscope baseline", "Files" and "Links"** - "Board", "KiCad" and "Components" are headings, no entries. **A page's
headline and a sentence naming an entry say its group too** ("Board: Name", "KiCad: Files", "KiCad: Important signals",
"Board: Schematic images", "Board: Credits", "Components: Pinout" with none picked - the code and the notes below still say
"Board status", "Board name" and "KiCad data" for them; the page "Overview" is just that, owner request, 2026-11-03: it also
names a tab, so never a bare "Overview" in a sentence about the page). Counts beside them - the KiCad files (its FILES counted, read off the UI thread -
`TabDrafts.ShowKiCadCount`, `ContributeBoardParts.KiCadFileCount`; for a draft held in memory counted
again only when its file list changes or "KiCad data" catches up - `thisKiCadCountedFrom`, code review
2026-10-30: every edit in the pane walked the KiCad folder; the KiCad panel's Summary says where that
number comes from, `KiCadImportSummary.Files` by the same names), and the rest (`ContributeBoardParts`; KiCad data opens its panel, the
rest open in the pane). **The important signals are named `ComponentPaneWording.ImportantSignals`** where the entry is
meant, and "Important KiCad signals" in the plain words of the undo steps and "Review changes"
(`DraftStepWording.ImportantSignals`); the sheet keeps its stored name, "Important signals". **Its entries carry no
tooltip** (owner request, 2026-10-30; a component's page in the red that stops Submit says why). **Another board shown selects
"Overview"** (owner report, 2026-11-01). On the
right ONE of the table, the component pane, the KiCad data panel, Board name, a component's page saying where to pick one, or Board status. **No page there has a Close button** (owner request, 2026-10-30: "remove
those 'Close' buttons on all those pages, as they are not needed anymore"): "Board status" is the way
back (`TabDrafts.ShowBoardStatusAsync` - closes the pane, the KiCad panel and the table, each as its
own close does, and the components' list), and it is SELECTED whenever nothing else is open. Only the
new component's form keeps its Cancel (`ComponentPane.CloseRequested`) - it adds nothing. **The splitter beside the left column is a 4px column in the global GridSplitter style**, as
the Schematics tab's (owner request, 2026-10-30: "bulky and visible" - `TabDrafts.SplitterWidth`; the
previews' handle on a picture card is drawn the same, a 4px bar in the `Splitter` brush). **THE COMPONENTS ARE PICKED ON THE FAR LEFT,
WHERE CRT'S LISTS STAND** (owner request, 2026-11-03: "have those lists work as selector for the component. Only one component should
be possible to select at a time"; a search and a list beside the tab's column until then; `Main.ContributeLists.cs`), so the column has only
**"Add component", just below the "Board" panel** (on a low window the tree scrolls instead, `TabDrafts.AddComponentKeepsAtLeast`).
**THE TAB HAS LISTS AND A FILTER BOX OF ITS OWN IN THAT PLACE, NEVER THE OTHER TABS' LENT TO IT** (code review, 2026-11-04;
`ContributeCategoryListBox`, `ContributeComponentListBox`, `ContributeSearchTextBox`, looking the same by `ComponentRowTemplate` and the
`SideList` styles - lent until then, every switch swapped rows, selection mode and words, which took a guard wherever a list was touched,
and every review found another way to lose a selection in it): **showing the tab changes only which are visible**
(`FollowContributeTabInLists`), the keyboard in "the filter box" staying in it. The tab's show its `ComponentItems`/`CategoryItems`, which
follow the draft as it is edited (`BoardForList`) - the board on screen is read again only once the pane closes - and **the Schematics tab, the
Overview and the rest read only `ComponentFilterListBox`/`CategoryFilterListBox`, whichever tab is shown**. **ONE SELECTION FOR BOTH
TABS' LISTS** (owner request, 2026-11-08: "always keep the same selection for the left-side panel "Category" and "Component" lists,
meaning it should not change selections when shifting between e.g. "Schematics" tab and "Contribute" tab" - every category ticked the
first time and the tab's own pick until then). **AND THE SAME LISTS** (owner request, 2026-11-09: "Toggling between tabs (e.g.
"Contribute" and "Schematics") should keep the exact same components and categories selected, and it should not change position in the
lists ... it should be the exact same lists" - only what was chosen on the tab went back until then, each filter box its own and each list
at its own place): entering the tab takes EVERYTHING the other tabs' lists show - the categories ticked, the word in the filter box (it
narrows here), the components selected (`TakeListsIntoContribute`, `TabDrafts.TakePickFromOtherTabs` - opened where a component's page or its
table shows) - and leaving it gives everything back (`GiveListsBackFromContribute`): the ticks as the board's saved filter, as a tick there
is, the word narrowing their list WITHOUT selecting all it finds (typed there it does), the components picked selected and lit, and held
for the load that follows (`_selectionToKeep`). **Each list opens where the one shown before it stood** - the same row at its top
(`ListPosition`, `StandOf`/`PutAt`; the tab's component list has `AutoScrollToSelectedItem` off too, or a pick scrolled it after). **A side
nothing was done on hands nothing over** (`_contributeSaidAtEntry`, `_othersSaidAtExit` - `ListsSaid`): lists that are the same stay
exactly as they were, a pick a word hides on the tab included, which the other list cannot hold. Nothing is handed across while either set of
lists is of another board, or still being read (`ListsAreOfOneBoard`) - entered then, the tab takes them as its lists come
(`OnContributeListsShown`). What is ticked and typed here is kept per board for the run (`ContributeListState`): the categories UNTICKED and
the words typed, so a category the draft makes is ticked by itself, and a board shown here before keeps what its lists said here
(`ContributeListState.Kept`) through another board shown and back (`ShowContributeTicks`; a category going as the lists are read again is nobody's choice -
`IsReadingComponentLists`). A component with no category has no tick to hide it by, and stays listed. **CRT sets the filter boxes only through
`ShowComponentSearchText` and `ShowContributeSearchText`** (code review, 2026-11-04; measured): Avalonia POSTS `TextChanged`, so a flag
around `Text =` has been lifted when it comes, and 200 ms later the filter replaced the lists and let go of the selection. A `TextChanged` saying what the lists show (`_componentSearchInEffect`, `_contributeSearchInEffect`) is nothing to do. **A word in the tab's box is filed under the board it was typed for** (`_contributeListsBoard`, moved as soon as another board is chosen - `FollowBoardInContributeLists`), **and a load ending leaves a word not taken yet and takes it** (`UseContributeListsOfBoardShown`). **SEVERAL COMPONENTS ARE PICKED WITH Ctrl OR Shift AND EDITED AS ONE** (owner request, 2026-11-08: "I want to be able to mark multiple
components and when doing that I am bulk editing whatever data I changes"; the proposal agreed the same day - one at a time until then;
`SelectionMode="Multiple"`, `TabDrafts.thisPickedSeveral`/`PickedLabels`, `ComponentPane.Several.cs`, every rule CRT.Data's `ComponentBulk`):
a khaki bar names them - **the number and each name in bold, nothing between them** ("Editing **2** components: **RP7**, **RP8**";
owner requests, 2026-11-09) - and says every change reaches all of them, its second line what only some have on a list page or why a page is
held back, nothing on "Basics" ("1 field here differs ..." went the same day: "no need for that"; `SeveralComponentsWording`); the label is
off; a field they differ in is EMPTY, "Differs - N values" in it, so nothing is set until something is typed or picked, then on all - **and
WHILE IT HAS THE FOCUS, never under the pointer, their values are listed under it, each once with whose it is, narrowed to what is typed**
(owner requests, 2026-11-09: "show the values in a drop-down when I hover that field - just in the same way as in "Board: Links" for the
"Category" field", then "I do not want that mouse hover will trigger that list ... Only when cursor is active in a field it should show the
list ... where I can start typing also and then it will filter the list"; `DiffersPopup`, `ComponentPaneDifferingValue.Matching` - a note
with formatting listed and found by its words; the empty value too, which nothing typed could say): one clicked, or lit by Down/Up and
picked by Enter, is set on all of them - **the lines take no focus**, so the box keeps it and a click is no box left; **what is typed there
waits for Enter, a pick or the box being left, no typing pause** (half a word would go to all of them while the list is read), and the
list's keys are taken by the pane's own tunnelling key handler first (`TakeDifferingListKey` - its Enter would otherwise commit the typed
filter); a drop-down list's values come by the keyboard only, its own list opening on a click; a list page lists the rows ALL of them have (compared without
the label), a row changed, removed or added there is changed, removed or added on every one, and what only some have stays - no row of
several moves; **"Make all have the same data as [one] *1"** ("Make all like" until 2026-11-09 - owner request: "make it clear ... that it
then will affect only this data on this page"; the "*1" small, bold and raised, `FootnoteMark`) makes the page shown the same on all, ONE
step, the note under it saying the button changes this page alone (`MakeAllLikeNote`); **"This data is different per region" stays with
several picked** (owner request, 2026-11-09: "Can't it still have this, even if selecting multiple components?"): ticked for all, unticked
for none, half-ticked for some, a click making all of them so as ONE step (`ComponentPane.AllOrNone`, `SetRegional`); Pinout only while they share a package, Oscilloscope
baseline never (measured on one component) - neither offers "Make all like" then; nothing acting on one component as a whole is offered.
Each change is one step named after them all. **A click with Ctrl, Shift or Cmd is no click on the one picked** (owner report, 2026-11-08: "I cannot mark multiple components when I am in "Contribute" tab" - the list's Tapped, which opens again the one clicked, put the selection back to it after every Ctrl+click; `OnComponentsListTapped`), **and a pick overtaken by a newer one opens nothing** (`thisPickGeneration`, `thisPicksOpening` - opening is under the BusyOverlay and reads off the UI thread, so a click and a Shift+click right after it each opened, and the first, ending last, took the pick back to one; `HoldOpeningForTests`). **The other tabs' component list picks the same way** (owner request, 2026-11-08: "in "Schematics" then clicking one component only will TOGGLE that component on/off? I want it to work like "Contribute""): `ComponentFilterListBox` is `Multiple` - a click selects the one clicked alone, Ctrl+click adds or takes away, Shift+click a range. It was `Multiple,Toggle` from the first commit (2026-03-07), every click toggling. The category lists stay `Multiple,Toggle`: their rows are ticks. Tests of picking use real presses (`MainContributeListsTests.Ctrl_click_and_Shift_click_pick_several_on_the_tab`): `PickComponentsForTests` goes round the click. A page's problems are every picked one's (`ContributeProblems.OnEntry(..., selected)`).
**In "Table" the component sheets show the picked components' rows alone** (`BoardTableEditor.Components.cs`, `ShowOnlyComponents` - a
line over the table says whose; a sheet of the board as a whole is not narrowed), which narrows as a pill does - so "Replace" replaces in
them alone, a paste adds no rows, nothing moves. "Mark all" stays off on the tab. "Clear" goes back to how the tab starts - every category, nothing typed, no component picked, its page
saying where to pick one; the region buttons read `BoardForList` too, so ticking "Board: Regions" shows them at once. **THE OTHER TABS' LISTS STAY BEHIND THEM AS THEY WERE**, selection and scroll with them - **only a board read again reaches them, which drops a selection as any load does, so what was selected as the tab was entered is held** (`_selectionToKeep`, `HoldSelectionOfTheOtherTabs`; through every load while the tab is shown and the first after it is left - `LetGoOfSelectionShown` - until somebody chooses or types), **before all that a word in the box finds, nothing selected too** (`ShowListsOfBoard`, `ApplyRegionFilterAsync`; code review, 2026-11-04). **The board on screen read again keeps its rows until the new ones come, and those come selected in ONE go, the list where it stood** (owner report, 2026-11-05: "it slowly populated the list of components ... and then marked all components"; `LetGoOfListsForLoad`, `SelectInComponentList`; measured, 276 scrolls for 300 rows): row by row, each asked the list to scroll to it, a layout pass apiece. The list's `AutoScrollToSelectedItem` is off in the markup, as Avalonia also scrolls to a row not reached yet as the list comes back into view, so the one selection that must be seen asks for it (`SelectComponentByBoardLabel`). Rows kept like that have no board behind them for the moment `_currentBoardData` is null, so **whatever acts on the lists asks for it first** ("Clear" ended CRT; code review, 2026-11-05), and a read that finds no board lets them go (`LetGoOfOtherTabsLists`). **The rows kept take no click until the new ones come** (`OtherTabsListsTakeClicks`, looking the same - greyed out, the flicker would be back; second code review, 2026-11-05: a tick or a pick then was dropped without a word), **and take clicks again however the load ends** (`LoadSelectedBoardAsync` around `ReadSelectedBoardAsync`), or the lists would never take one again. **A load's last step lights up what the list has selected by then, whichever tab is shown** (`ShowHighlightsOfSelectionAfterLoad`), **and the end of the KiCad load lights its traces** (`LoadKiCadProjectForCurrentBoardAsync`; code review, 2026-11-05: that load lets go of them, and a selection kept came back with rectangles alone). **BACK ON THE TAB EVERYTHING STANDS WHERE IT STOOD** (owner request, 2026-11-04: "navigate to the
exact same position ... if toggling between the main tabs"): a tab not shown is only detached, so the pane, the left column and the table keep their
page, entry and scroll by themselves - measured, and held by `TabDraftsPositionTests`, as anything reading them again on the way back would lose it - and the lists are only hidden.
**The list stands outside the tab, so "CRT has to be updated" does not cover it**: a pick there opens nothing. **The entry open on
the right is shown selected, worked out from what is open every time** (`TabDrafts.EntryOpen`, `ShowNavSelection` - never a flag beside
the pane). **THE COMPONENT PICKED STAYS SELECTED IN THE LIST WHATEVER ELSE IS OPEN** (`thisPickedComponent`; owner request, 2026-11-03),
following a rename in the pane, until another board is shown or neither the board on screen nor the draft held in memory has such a component (`FollowPickedComponent`; the board on screen is behind for a moment once the pane or table closes); a click on it opens it again though no
selection changes (`OnComponentsListTapped`). **"Components"'s entries are ITS pages** (`ComponentPane.Page`, what each holds beside it -
`ComponentPane.PagesShown` from the rows on screen, `ContributeEntries.FactsOf` for one not open - and red while something on it stops
Submit); **with none picked the entry says where to pick one** (`NoComponentPanel`, `thisNoComponentPage`), and a component picked then opens on
that page. **"UI" OR "TABLE"** (owner request, 2026-11-03: "when I select e.g. 'Board: Schematic images' then I will see the table for
'Board schematics' in the content area, instead of the normal UI elements"; `ShowViewAsync`,
`thisTableMode`, for the run; "Table view" and "Close table view" until then, a try-out): **an entry with a sheet shows it, the sheet tabs
gone** (`ContributeEntries.TableOf`; `ContributeEntriesTests` fails on a sheet with no entry), **the left column STAYING** (2026-10-29's
"the table takes the whole workspace" is over), the same entry kept as the view is switched. **Five entries are no sheet** ("Overview",
"Name", "Regions", "KiCad: Files", "Categories"): they show their page under `NoTableNotice`. **The new component's form is no entry, so the switch is greyed out over it** (`EntryOpen` null; code review, 2026-11-04). **"Component images" is two entries**, one
sheet (CRT.Data's `BoardTableSheetParts`, below). A component picked with "Table" on goes to its first row of the sheet of the page it stood
on (`GoToRowsOfComponent`). **A pill or a search moving the table moves the entry** (`SheetShown`), and turns off the entries it shows nothing of,
as such a sheet's tab went (`ShowTableEntriesEnabled`) - **the five that are no sheet too, which neither looks in** (owner request, 2026-11-07;
`BoardTableEditor.IsFilteredByPillsOrSearch`); turned off, an entry is faded with no grey behind it. **What opens a page with a table of its own is the "UI" view, however it was asked for**
("Edit component", `OpenPaneOnDraftAsync`), **and a table opened from elsewhere the "Table" view** ("Show in the table",
`OpenTableOnDraftAsync`). **Submit on a draft with errors stays in the view picked and goes to the FIRST error** (owner request,
2026-11-13: "use the current view as-is, and then navigate to the problem"; `ShowErrorsBeforeSubmitAsync`, the first by
`ContributeProblems.FirstError`, opened as its "Open [U7]" opens it - in "Table" the cursor on its cell). The tab's lists
are ONE collection each, changed in place (`InPlaceList.Sync`, never inside itself: a category that goes is a selection changed while it
is changing, which nobody chose - `IsReadingComponentLists`) - replaced, the list scrolled to its top and let go
of its selection after every save, **and with the list's own scrolling off while they change** (`ReadComponentLists`, owner report, 2026-11-04: every row put in above the selection moved its index and asked to be scrolled to it, 392 scrolls for 399 rows, seen as the list scrolling down slowly; it comes back to the selection once, only when that moved); a selection set from code to follow the pane opens nothing
(`thisFollowingComponentSelection`). **A selection the arrow keys move opens its component only once the
keys pause** (`TabDrafts.ComponentKeyPause`; Enter at once, a click at once - code review, 2026-10-30:
each component passed was opened and saved under the BusyOverlay, which took the next key);
`ShowNavSelection` leaves the list where the keys put it while that waits. **"Pictures" is "Schematic
images" wherever the part is named**
(owner request, 2026-10-29 - `ComponentPaneWording.SchematicImages`; the undo steps, "Review changes"
and the readiness step too; a COMPONENT's pictures stay pictures), and **Files and Links are two
parts** (`PaneBoardPart.Files`/`Links`, "Files and links" until then). **The left column's width is
dragged at its splitter and kept PER BOARD** - a board never dragged on takes the width dragged last
(`ContributeWidths`, `UserSettings.ContributeNavWidthFor`, `TabDrafts.Splitters.cs`; seams handed in by
`Initialize`, so a test's tab never touches the settings).
**The table and the pane are views of the board SHOWN** - showing another board closes them
(`CloseTableForAnotherBoard`, `CloseComponent`), and the left column reads the draft as they
left it (`BoardForList`, the pane's "Draft" marks in `thisChangedHere` until Main shows the board
again). **That close cannot be called off and asks nothing** (code review, 2026-10-26: Cancel left
the table on the previous board's draft under the new board's header): what the table holds goes
into its draft and a save starts; one that fails waits in memory for its board or quitting.
**Closing the table settles ITS board's draft only** (`CloseTableAsync` -> `SettleTableEditsAsync`);
`ConfirmLeavingTableAsync` - every draft - is quitting's. **One timer saves every draft no editor
holds** (`SaveDueDraftsNoEditorHoldsAsync` over `DraftSessions.Due`, started by `Initialize`); the
table and the pane save their own, whose Saved events the row and the board on screen follow. Every
pool save is `DraftSession.SaveAsync` - never another `Task.Run(session.Save)`. **A save waiting for the one in flight waits
only while that one is UNFINISHED** (`thisSaveInFlight is { IsCompleted: false }`, the pane's and the table's; owner report,
2026-11-06: CRT froze for good, a note typed and the "Resources" tab clicked): the finished save's own continuation clears the
field at the priority it began under - the save timer's, low - so a save asked for from a click came first, found it still
there, and `await` on a finished task looped for ever on the UI thread. A tool for the next hang: `dotnet-stack report -p <pid>`
(installed with `--tool-path`) names the method the UI thread spins in.

- **"Draft" IS THE ONE WORD FOR "DIFFERS FROM THE PUBLISHED BOARD"** (owner request, 2026-11-02: "Changed" until then in the
  Contribute tab's list and the pane's header; the component list on the left of CRT always said "Draft"), **and A NEW BOARD HAS
  NONE OF IT** - nothing is published to differ from: no mark in either list, on the pane's header or a board part, no tint on the
  Schematics tab (`DataManager`'s summary is Empty with no published board) and no "Undo changes to", in the pane
  (`ComponentPane.IsComponentChanged`) or "Review changes" (`ReviewChangesAsync`).
- **A CREDIT IS ALSO A STEP OF THE BOARD'S HISTORY: ITS "Main contribution" AND ITS "Date"** (owner request, 2026-11-14:
  "two more columns ... we get a cronological order and a little more details on what has been done"; owner decisions, asked:
  "New credits only", "Set by the server at publish", "Always kept in date order"; and 2026-11-15: "the existing credits should
  actually have NO date at all - but all new credits must have it set"; every rule CRT.Data's - `CreditEntry`,
  `CreditOrder`, `PublishedCredits`). The main contribution is a note with formatting (`[RichNoteMarkup]`, a NoteColumn),
  **required on a credit the board has not published AS IT STANDS** (none published before had one, and a contributor fixing a
  typo must not write them) - **AND EACH PUBLISHED CREDIT STANDS FOR ONE ROW** (owner report, 2026-11-15: the credit made for a
  change came out the same as a published one, no main contribution, and was submitted so - asked by its values alone, it "stood
  as published" too): which rows stand is said of the LIST, `PublishedCredits.Judged` (one-to-one, the first in the board's order;
  BETA's and stable's together count a credit once), then `BoardRowRequired.EmptyColumns(row, needsContribution)` and
  `CreditLimits.TooLong(row, judged)` per row - never `PublishedCredits.Has` alone, which says only that such values are
  published; the pane's row needs it when sent (`IsNew`, one-to-one too) or changed. The checks take the published credits in
  `BoardCheckRows.PublishedCredits` - the table its baseline's, a draft its published board file's
  (`DraftStatusReader.PublishedCreditsOf`), the server BETA's and stable's at create and amend (`PublishedTreeView.Credits`) -
  **null leaves it unjudged**, only the finalise (it has no view of the published board; the create judged the same rows).
  **The date is the server's**: empty in a draft ("Dated when published"), and an empty date on the DRAFT side is no change
  (`[SetWhenPublished]`, a sheet's `SetWhenPublishedColumns` - the differ and the table's cells; else a draft fully published
  read "1 row changed" and never retired). **A credit from before the history has NO date, for good** - the conversion
  leaves every credit as the workbook has it - **so an undated credit is either old or not published yet, and only the
  PUBLISH can tell them apart**, against the published board (`CreditOrder.Dated`, in `PublishMerge.WithCreditsDated`): each
  published credit answers for ONE credit sent - its very values first (category, sub-category, name, contact, main
  contribution), then its category, sub-category and name - and a credit answered for keeps its published date, or its
  having none; every other one is NEW and gets the day - **WHATEVER DATE IT WAS SENT WITH: a new credit cannot be back-dated**
  (owner decision, 2026-11-16: "Should not be possible to back-date - new contributions, not seen before, must be set when board
  maintainer pushes this to BETA and STABLE"; a promotion copies the date BETA's publish set), while a credit the board has keeps a
  date sent with it - a maintainer's correction. The review shows a credit sent undated with the board's published
  date, and a new one undated whatever it was sent with (`CreditOrder.WithPublishedDates`, in `PublishMerge.Build`); "Board:
  Credits" says "Dated when published" of every one the published board has not (`CreditOrder.NotPublished`), a date typed in it
  or not. **A credit's identity holds its main contribution when it has one**
  (`BoardDraftNaturalKeys.ForCredit`): the same person - or "Unknown" - credited again for the same kind of work is a row of
  its own. A date given that cannot be read is the error `credit.date_unreadable`. **Kept with the undated first, then oldest
  first by day**, sorted by the server at every publish (`CreditOrder.Sorted`) - "Board: Credits" (no drag handle) keeps the
  board's order, a credit added last, and the "About" tab shows them as the board holds them, each with its date and main
  contribution, its text saying the list both credits and records the board's history. Server 11.0.0.
- **THE CREDIT FOR A DRAFT'S WORK IS A ROW OF "Board: Credits", NEVER THE SUBMIT DIALOG'S** (owner request, 2026-11-15: "remove
  it from this modal, and have this directly done in the "Board: Credits" data, so the user can see how it will show ... have it
  mandatory ... as soon as the user does a modification for an existing board, then it will populate a new entry"; asked the same
  day: "CRT's Submit only", a new board "Its starting rows", no name "Write "Unknown""; every rule CRT.Data's `SubmissionCredit`):
  **the credits a draft SENDS are those the published board does not have** (`CreditOrder.NotPublished`, `SubmissionCredit.SentWith`)
  - framed in green on "Board: Credits" with a strip saying so and that the maintainers may change it (`Border.MovableRow
  .SentWithSubmission`, `SubmittedCredit_*` in both themes, by the row's `IsNew`). **The first change worth a credit adds ONE such row
  IN THE SAME STEP** (`SubmissionCredit.Follow`, run by `DraftSession.Prepare` as `DraftSession.FollowUp` - set by `DraftSessions` on
  every session it opens once handed `CreditIdentity`, which `DraftManager.Sessions` is: `UserSettings.CreditName`/`CreditContact`;
  **judged against the board as PUBLISHED NOW** - the work and the credits sent alike, as Submit and the server judge a submission
  (`DraftSessions.PublishedBoard`, `BoardToJudgeAgainst`; code reviews, 2026-11-16: against the draft's base, a credit an earlier
  submission of the draft sent, published since, still counted as sent, and with only the credits judged against the board now,
  that published work counted again at every edit) - the draft's BASE, `DraftSession.BaseBoard`, only when that cannot be read, so
  a new board - neither - gets none; both read as the session opens, so an edit finds them kept): "What" and "Which part of it" the
  kinds of work (`SubmissionCredit.Offer` - within `CreditLimits`, too many kinds being "Board data", too many parts ending ", ...";
  a remembered name or contact past its limit left out, never cut),
  no main contribution, which `BoardRowRequired` then holds Submit to. While its "What" and "Which part of it" are as written they
  follow the work; with no work left a row nothing was written in goes; a credit of the contributor's own gets none beside it; the
  edit that took the sent credits away adds none back. **One undo takes a change and its credit together**, and a change that did
  more than its editor asked says so (`DraftSessionChange.FollowedUp`) - **the table builds itself again on its own edit then**
  (`BoardTableEditor.DraftSession.cs`), or its "Credits" sheet missed the row. **Before Submit a credit missing is put back as one
  step - unless the contributor took it away to have none, below** (`TabDrafts.EnsureCreditForChangesAsync`, `SubmissionCredit.Ensure`,
  `DraftStepWording.CreditForYourChanges`), and **once
  the send is ACCEPTED** the sent credit's name and contact remembered - only of a published board's submission whose sent credits
  all name ONE person, never "Unknown", never a new board's (`SubmissionCredit.ToRemember`, `RememberWhoIsCredited`; code review,
  2026-11-16: nothing says which credit is the contributor's own, and the first one sent - a starting row crediting a scan's
  author - became the next draft's credit). A published board that could not be read says nothing of which credits are sent:
  none then make the summary (`SubmissionCredit.KnownSent`). Work that deserves no credit (`CreditSuggestions`:
  the credits alone, the KiCad data, a calibration, an order) needs none. **A CONTRIBUTOR MAY WANT NO CREDIT AT ALL, THE
  CREDIT STAYING THE DEFAULT** (owner requests, 2026-11-24: "I want a possibility for the user to opt-out of the credit ...
  when I contribute something, then I do not want to have a new line generated", and "A credit should still default to be
  mandatory" - no Configuration setting for it): taking the credits sent away - "No credit for my changes" in the green strip
  (a published board's draft only, and only while ONE credit is sent - with more it would take away somebody else's; code
  review, 2026-11-24), "Remove", or the row deleted in the table - says none is wanted (`SubmissionCredit
  .NoCreditAfter`, run with every edit by `FollowWork`), and then no change and no Submit (`Ensure(..., noCredit)`) adds one;
  "Board: Credits" says so with "Add a credit for my changes" (`SendsNoCredit`; the part's credits - framed as sent, needing a
  main contribution, offering the button - are judged against the board the session judges by, `ComponentPane.JudgedAgainst`,
  and the button only while there is work worth a credit, `SubmissionCredit.HasWorkWorthACredit`; the host's
  `EnsureCreditForChangesAsync(..., evenIfNoneWanted)`, which reads the wish after the editors handed over), and the summary is the changes.
  **Kept per draft** (`DraftSession.NoCreditForWork`, read from the marker's `NoCreditForWork` as the session opens, written with
  the next save through `DraftMarkerStore.Update` - what changes one field of a marker in use goes through it, one at a time per
  marker - null unless so) **and in the history** (each step keeps it with its content, so an undo of "Add a credit for my changes" puts the
  wish back; code review, 2026-11-24): a credit sent outweighs it everywhere, and no work left - or work begun anew from none -
  ends it. **The server does not ask for one** (owner decision) - a
  maintainer's edit straight to BETA and an amendment need no credit row. **The Submit dialog asks for the address alone; "What did
  you change?" is gone too** (owner request, 2026-11-15: "there is no need to ALSO specify the detailed changes in this field"): the
  submission's summary - the queue, the maintainers' mail, the board's history, "My submissions" - is the sent credits' main
  contributions in plain words, else the changes as "Your changes" says them (CRT.Data's `SubmissionSummaryText`, cut to the
  server's `MaximumSummaryLength`; worked out by `TabDrafts.SubmitAsync`, handed to `SubmitDraftWindow.Initialize`) - never empty,
  or the server's `summary.missing` warning would ask for a sentence with no box for it. **ONE board per submit** (owner request,
  2026-11-15) - the other drafts were offered to go with it from 2026-10-26 (slice 5) until then; `SubmitDraftWindow.OtherDrafts.cs`,
  `TabDrafts.SubmitOthers.cs`, `SubmitDraftsWording` and the dialog's credit (`CreditSuggestions.OneFor`, `AddCreditsFirstAsync`) are
  in git history.
- **A CREDIT'S SHORT FIELDS ARE ONE LINE** (owner request, 2026-11-15: "this should be a one-liner only"; asked: 60 / 60 / 50 / 100;
  CRT.Data's `CreditLimits`): "What" and "Which part of it" at most 60 characters, "Name or handle" 50, "Contact" 100 (eight
  published contacts are web addresses of 57-60), trimmed - on a credit not published as it stands, as its main contribution. The
  error `credit.too_long` on the cell in both scopes, so the server refuses it (server 11.0.0); the pane's boxes take no more
  (`MaxLength="{x:Static data:CreditLimits...}"`). **The main contribution at most 500 characters of its words** (owner decision,
  2026-11-16: "Shouldn't this be enough to state the most important things? ... let us start with this"; `CreditLimits.MainContribution`,
  counted by `RichNote.PlainOf` - formatting marks are no characters), the same error and rule.
- **A NEW BOARD'S CREDITS START WITH THEIR ROWS** (owner request, 2026-11-02; CRT.Data's `NewBoardCredits`,
  `TabDrafts.NewBoardCredits.cs`): one per schematic image, "Board data", "Oscilloscope baseline" per region - to be filled in
  or deleted. Nobody named is an error on purpose (`BoardRowRequired`), so Submit waits. Offered as "Board: Credits" opens, as
  the table opens and before Submit - only while the board's entry AND the marker say it is new (`entry.IsDraftOnly`:
  the marker alone still says so once the board is published here), ONE step when anything changes. **Reading "Board status" changes
  nothing in the draft** (code review, 2026-11-02: an Undo there read the board again, which offered the very step back with the Redo
  gone, and its marker write ran into "Board: Name" moving the folder): it says how many rows are to come
  (`NewBoardCredits.RowsToAdd`, `BoardReadiness.CreditsToFillIn`). **The left column goes by what is held in memory on a new board**
  (`BoardForList`), so it counts them as they come. **Each row ONCE - what was offered
  is in the draft's marker (`DraftMarker.CreditsOffered`), so a row deleted or undone stays gone**; a row nothing was typed in follows
  the board (an image renamed or deleted, regions ticked), one with a name, a contact, its main contribution or a date written in
  stays (`NothingTyped`; code review, 2026-12-07: a row with only its main contribution written went). **A step that took a row away, undone, puts the
  marker back** (`CreditsFollowedBoard`; code review, 2026-11-02 - the rows are the step's and what was offered the marker's), so the
  next offer follows again: the old name's row was left for good and the new name's never added.
- **Each replacement part, picture and oscilloscope baseline stands in a dark gray frame, "Applies to" its last field** (owner
  request, 2026-11-01; App's picture cards' look, `Border.PaneEntry`), and a picture's note is a box of several lines while empty too.
- **A COMPONENT'S PAGES ARE ENTRIES OF THE LEFT COLUMN, THE PANE HAS NO TABS** (owner decisions, 2026-11-01: "too massive, if all data is
  filled"; tabs over the pane until 2026-11-03: "no tabs in the 'component view'"; `ComponentPane.Pages.cs`): Basics (its rows: "1" when the
  region is not different, "2" if it is), Replacement parts, Pinout, Pictures, Oscilloscope baseline, Files,
  Links, each saying how many it holds and red while something on it stops Submit (no category, a pin past the case, a baseline
  lacking its signal name or image - said under it as it is shown - and a link's address `IsRefusedLink` refuses). One shows; **every section stays
  filled behind the one shown**, so what the pane commits is what it always was (a test reaching a hidden section's row
  CONTROLS calls `ShowPage` first: no container is made in a section not shown). **The page stays as another component
  is picked.** Its **label is a box under Basics** (owner report, 2026-11-01: "unable to rename"; there was none):
  renamed on Enter or when left, never on a typing pause, every row moving with it (`ComponentPaneEdits.WithLabel`,
  rectangles too - `DraftEditRules` follows only a row whose other cells stayed); a label another component has stays
  in its box with the reason; an undo of it finds the component again (`FollowRelabelInDraft`, below); the rows are not read again
  (`ShowRelabelled` - a pin just added and a baseline held back went with them, code review 2026-11-01). Worklogs on this
  machine keep the old label, as for a rename in the table.
- **A BOARD MAY COME IN REGIONS OF ITS OWN** (owner request, 2026-11-09: "do the region steps 1-9, so we are prepared for other
  regions" - for hardware no computer of the time: a stereo, a console sold as "EU" and "US"; `BoardRegions.Of`, THE ONE RULE): the board
  file's `regions` lists them in the board's order, PAL and NTSC or names of its own; a board that lists none comes in PAL and NTSC when a row
  says either, as before - a row's other word never makes a region. **Every published board looks exactly as it did.** A name is 1 to 20
  letters, digits, spaces and "- + / ( ) .", never "All regions", each once, at most 6 (`BoardRegions.NameProblem` - the pane, the table and
  the server's `regions.unknown` alike, server 10.2.0). **"Board: Regions" is ONE tick, "This board comes with multiple regions", and every
  region listed in its button's colors** (owner request, 2026-11-09: "have the checkbox state "This board comes with multiple regions" and
  then list all regions and its colors? It should be possible to reorder the list of regions up/down" - a PAL and NTSC tick with the board's
  own regions under it until then; `ComponentPaneRegionRow`, its pill `Border.RegionPill` styled by a class per set so the theme and a
  color set for PAL and NTSC follow): ticked on a board with none it comes in PAL and NTSC, unticked in none - not while a row says a region
  (`BoardRegions.WithRegions`); "Delete region" only while no row says it and more than `FewestRegions` (2) are left
  (`BoardRegions.CanDelete` - the last two go by unticking), why not said ONCE under it, its count bold ("**2** rows of this board have it
  applied, so it stays ..." - owner request, 2026-11-09: a count beside the pill too was "double-wording"; `theme:BoldRuns.MarkedText`, the
  attached property a template's block shows a marked sentence by), a drag handle or Alt+Up/Down on its row for the buttons' order, ONE step
  (`BoardRegions.InOrder`), "Add region" by name under the list. **The buttons under the component list are one per region, in the
  board's order** (`Main.LayOutRegionButtons`; PAL's and NTSC's are the named buttons they always were, a board's own made for it, three to a
  row - `RegionButtonLayout`, `Controls/RegionButtonGrid`). **Their grids' rows and columns are FIXED in the markup, never changed in code**
  (owner report, 2026-11-09: CRT threw at launch, `ArgumentOutOfRangeException` in `Grid.GetMeasureSizeForRange`): **Avalonia 12.1.4's
  Grid keeps each child's cell as last laid out and does not look again when its definitions change** - only a child added or removed,
  or its Grid.Row/Column, makes it - so a grid that lost a column measured a hidden button against it. The list's is six equal columns
  6px apart (`ColumnSpacing`), a button spanning three (the halves "*,6,*" gave) or two, over two rows; the popup's two Auto columns.
  A new grid whose definitions would change at run time is built the same way (`MainWindowTests`, `ComponentInfoWindowTests` lay them out
  shown, board after board). **And so on the popup** (stacked from its footer's bottom, PAL and NTSC where they
  always stood - `PopupCellOf`), each own region in one of four colors (`RegionChoice.ColorsOf`, `Schematics_Region_Own1..4`, the label over
  the picture too). "Applies to" lists the board's regions (`ComponentPaneRegionalRow.UseRegions`, `AppliesToChoices(regions, ...)`), a
  component told apart per region gets a row in each, and the device form lists them (`OwnedDeviceWindow.BoardRegionsAsViewedAsync`). **The
  region shown** is the one picked on that board when it is one of its own (`UserSettings.RegionOfBoard`, `regionByBoard`), else the one
  picked anywhere - `region`, which CRT 3.x reads, so it only ever holds PAL or NTSC - else the board's first (`RegionChoice.ToShow`, as a
  board loads). A change of the list is said by name ("This board now comes in PAL, NTSC and Japan versions" - `BoardRegions.ChangedLine`;
  the review's summary and the history carry `regionNamesBefore`/`regionNamesNow`, null from before meaning PAL and NTSC).
  **A REGION MAY HAVE COLORS OF THE BOARD'S OWN, IN THE BOARD DATA** (owner request, 2026-11-11: "set the background color, and then you
  should calculate the complementary text color ... I would also like to be able to set the text color"; asked, "In the board data"; every
  rule CRT.Data's `RegionColors`): the board file's `regionColors` (`region`, `background`, `text`, written only when any), "#RRGGBB" ONLY -
  the error `regions.color` on both sides, server 10.4.0 - an empty text being black or white, whichever has the higher WCAG contrast ratio
  (`ContrastText`; SeaGreen takes black by it). `SubmissionRows.RegionColors` null keeps what is published; `regionColorsChanged` on the
  review's summary and the history; a change of them is a change of the draft, said in "Review changes". A region deleted or all taken away
  takes its colors (`RegionColors.Tidied`). With none, a region keeps CRT's colors. Every place a region is drawn asks: the buttons by class
  `BoardColors` and their own resources (`RegionPaint.UseBoardColors`, styles in App.axaml after the per-region ones), the labels over the
  pictures by `RegionPaint.PaintLabel`, the popup by `ComponentInfoWindow.RegionColorRows` (set by Main before `SetComponent`), and "Board:
  Regions" by two pickers on each region's own line (owner request, the same day: "one line instead of 2 lines"), "Automatic text color" and "Reset colors", committed on the typing pause as a picture's colors are. **A
  region's pill is not bold** and is drawn as its lit button (2px edge in its background). **An own region's button shows its name in a
  `RegionButtonGrid.NameBlock(button)` bound to the button's text color** (owner report, 2026-11-11): App.axaml's style for every TextBlock
  painted it in the window's text color, black on the region's green. **Under each region its components are listed** (owner request,
  2026-11-11; `BoardRegions.RegionHolding.Components` - every component with a row saying it, those told apart in every region too: on a PAL and NTSC board that is nearly every one), the first seven as buttons (a hand over each) opening each on "Basics" in
  that region (`TabDrafts.OpenComponentInRegionAsync`), "... and **N** more" and "Show all" for the rest as the last item of the same line, the pill and both pickers
  one height (`ComponentPaneRegionRow.LineHeight`), and the board files and links counted.
  **The "Regions" entry of the left column keeps its word whole**, the names cut short with "..." in the room left (owner report, 2026-11-11:
  six long names took the row).
- **REGIONS** (owner decisions, 2026-11-01: PAL and NTSC or none, stored and published, on a page of their own;
  `BoardRegions` - THE ONE RULE, replacing `HasExplicitRegionComponents`, which asked the component rows alone, so regional
  baselines on a board with no regional component hid the buttons and one region's baselines for good). "Board: Regions" is
  one tick, `regions` in the board file (written only when set - every other board keeps its bytes; no conversion: a board
  without it is worked out from its rows), not removable while a row says a region. It travels as `SubmissionRows.Regions`
  (null keeps what is published, as the pins; a name `BoardRegions.NameProblem` refuses - anything but PAL or NTSC until 2026-11-09 - is the error `regions.unknown` on both sides -
  code review, 2026-11-01, Security: it reached the publish as sent, server 7.0.0), counts as a change of the draft (`DraftOtherChanges`, retirement, "made only
  to look") and is said in "Review changes", the review and the board's history (`RegionsNow`). **THE REGION IS SWITCHED BY THE BUTTONS
  UNDER CRT'S COMPONENT LIST, no others** (owner request, 2026-11-03: "use the regions from the left-side instead of adding new region
  buttons in the component pages"; `Main.PickRegion` -> `TabDrafts.UseRegion`): a line says which region a page shows where it depends on it, **the region in bold**, as a
  regional row's "The **PAL** version" line (owner request, 2026-11-09: "please bold the selected region"; `ComponentPane.ShowRegionShown`) - **Basics and Pinout while their tick is ticked, always on
  Replacement parts, Pictures and Oscilloscope baseline**, each listing what the region shown shows.
  **"Files" and "Links" LIST EVERY ROW of the component** (owner request, 2026-11-03: "the complete list can be viewed and
  sorted ... it should work in same was as 'Board: Files' and 'Board: Links'"; `ComponentPaneEdits.AllFilesOf`/`WithAllFiles`, `AllLinksOf`/`WithAllLinks`):
  a row given another region stays where it is, and moves past any row. What a region shows of them is the popup's
  (`ComponentPopupContent.LinksOf`).
  **Baselines, pictures and replacement parts have "Applies to" per row, as files and links do** (`ComponentPaneRegionalRow`; of the first three, a row moved out of the region shown is let go of here and said -
  left, it was filed again at the next commit; a new part with nothing typed stays until it holds something - `HoldsNothingYet`;
  **a new part given another region waits, out of the draft and on the page, until the focus leaves it**
  (`IsWaitingToBeTyped`; code review, 2026-11-02: the typing pause took it half typed from under the caret, and a Tab to its next box
  would have too) - a commit nothing can wait out, closing or handing over, takes it as it is;
  **the box's list stays while it holds the word**: a list replaced in the middle of a pick undoes the pick, so a test of a pick picks IN THE BOX - setting `row.AppliesTo` saw nothing wrong, code review 2026-11-02); **Basics and Pinout a "This data is different per region" tick**, as those are sets
  (`WithRegionalRows`, `WithRegionalPins` - no step, the reason said, for a component with no pins, or one taken off in a region
  with none, which deleted every pin; code review, 2026-11-01). A new baseline starts in the region shown, as 99% are; a new picture in all,
  as 99% are; a new pin with its set - **a component's row per region says nothing of its pins**, the tick does.
  **A FILE OR A LINK, OF A COMPONENT OR OF THE BOARD, CAN BE OF ONE REGION** (owner request, 2026-11-02: "a new column with the
  region"; `Region` on the four row types, `region` in the board file written only when filled, the last column of their sheets but
  the board's two, part of a row's identity only when filled - `BoardDraftNaturalKeys`). **A BOARD FILE AND A BOARD LINK HAVE A NOTE**
  (owner request, 2026-11-06: "describe what this link or file is about ... For now I do not want this on the component files and
  links"): `Note`, several lines, a box under each row of "Board: Files" and "Board: Links", the last column of their sheets, `note` in
  the board file written only when filled; the "Resources" tab shows it under the name, its web addresses clickable and nothing read as formatting (`TextLinkRenderer.PlainLinkText` - it is typed in a plain box).
  A row with nothing but a note typed is a row (`BoardPartEdits.IsBlank`). The popup and the Overview list what their region shows,
  and the "Resources" tab what the region shown shows, following the switch (`Main.ShowResources`), the board's "Scope measurements"
  notes too (`ScopeMeasurementFiles.Of(board, region)`). "Board: Files" and "Board: Links", and a component's "Files" and "Links",
  list every row whatever region CRT shows - they are the whole lists - with "Applies to" as a column while the board has regions.
  **Any other word in that cell shows the row in neither region: a warning on the cell** (`row.region`, the table only). **A component in
  every region has rows of one region** - the usual shape - **so its rows are read in the region SHOWN, never its row's blank region**
  (code review, 2026-11-02).
- **A COMPONENT'S CATEGORY IS PICKED FROM A DROP-DOWN LIST, NEVER TYPED** (owner request, 2026-11-03: "Only in the 'Board: Category' we
  should allow for an input field, as this is the place we define a new category"): Basics (`CategoryBox`, its row's own spelling listed
  too, or showing it would change it - `CategoryChoicesWith`) and the new component's form (`NewCategoryBox`, saying where one is made when
  the board has none - `NoCategoriesToPick`); the label editor's prompt always was. **A file's, link's or credit's category stays a box to
  type in** - their lists are their own and nothing else defines theirs. The table's cells stay text too.
- **"Package" and a pin's "Direction" offer the usual words AND every other word the board's components use** (owner request, 2026-11-11:
  "Diskette" typed in the table is offered in the pane too; `ComponentVocabulary.PackagesOf`/`PinDirectionsOf` - after the usual ones,
  alphabetically, "Unknown" staying the last direction; `ComponentPane.ShowWordsOfBoard`, never under the package box's caret).
  **A baseline's "Expected reading" offers the readings the board's baselines already give, as it is typed** (owner request,
  2026-11-18: "when typing "h" it will show the "High""; `ComponentVocabulary.ReadingsOf`, ONE list for every row's box,
  `ComponentPane.ExpectedReadingChoices`, read again only as the component is shown and as a reading box takes the focus - never
  under a box being typed in, where a typing pause's commit would offer the half-typed word).
- **"BOARD: CATEGORIES"** (owner request, 2026-11-01; `ComponentPane.RegionsAndCategories.cs`, `BoardCategoryEdits`):
  rename, add, delete. **No list is stored** (owner decision: "kept until first used"): a category is the word its
  components carry, so a rename or delete is one step changing those rows - named as another it joins it, under its
  spelling; deleting asks where its components go. One no component uses is held by the pane per board until something
  does or CRT closes, and offered in the category boxes. Rows stay where they stand, so no order changes. **THE ORDER IS
  DRAGGED or Alt+Up/Down** (owner request, 2026-11-01: "alike Files or Links"; `BoardCategoryEdits.InOrder`): the order IS which
  is seen first in the rows, so it is one step moving those rows, said as the components' order; the components with none and
  one nothing uses have no handle. **Component
  categories only** - a file's, link's or credit's are their own lists'. **The filter beside the schematics follows**
  (code review, 2026-11-01): a category it has never seen is ticked, however it came - renamed, typed, edited in the table, a
  data update (`SavedCategoryFilter`; what the board had when it was chosen is kept, `SeenCategoriesByBoard`) - and one moved here
  keeps its components shown, even under a category the filter had unticked (`UserSettings.FollowCategoryMove`).
- **What Submit refuses, added 2026-11-01 (errors on both sides, server 6.0.0):** `component.no_category` ("No components
  must have an empty category" - the form's "Add component" needs one too; marked on the box, and on "Categories") and
  `pin.outside_package` (a baseline's or a pinout's pin past its package's count - `BoardDataChecks.PackageRefusing`, whose
  region rule is that a row for every region must be off EVERY region's case; nothing said for a case CRT cannot count, no
  package, or a pin named rather than numbered; "2 [64K]" is pin 2, while digits running straight into a letter are a name -
  a regulator's "12V", a 7400's "1A" - `ComponentVocabulary.PinNumberOf`). **Added 2026-11-02 (server 9.0.0):**
  `baseline.required_empty` - an oscilloscope baseline with no signal name or no image.
- **Directions: "Input" or "Output" for a pin carrying a voltage level as its signal too** (owner request, 2026-11-02: "Analog
  input" and "Analog output" went again after a day; a board holding one keeps it), **"Power" for the supply pin, "Unknown" last**
  - `ComponentVocabulary.PinDirections`.
- **A component opens in the COMPONENT PANE** (CRT 4.0 step 2's slice 3a, 2026-10-25;
  `ComponentPane`, `TabDrafts.Component.cs`; the plan: "A component opens in a pane, never in a
  maximized window"). **Its headline is "Component: " and the popup's title, "Component: U8 | CPU | 6510"** (owner requests, 2026-11-04;
  `ComponentPopupContent.TitleOf`, the one rule; the popup itself has no "Component:"). Basics (in the owner's order, 2026-11-04: board
  label, friendly name, technical name and short description down the left, category and part number on the right, every box one column
  wide - **"Purpose or note" under "Part number"** (owner request, 2026-11-09: "a new textfield (with formatting possibility) named "Purpose
  or note" ... why is it there etc." - `ComponentEntry.Purpose`, `[RichNoteMarkup]`, `purpose` in the board file written only when filled,
  a sheet's note column; a `RichNoteTextBox` with no height cap, each column of Basics a stack of its own so it grows down its own; **its bottom
  edge meets "Other technical details"'s in the left column** (owner request, 2026-11-09: "vertically align to the end-border of the "Other
  technical details""; a least height worked out after each layout pass, `ComponentPane.AlignPurposeWithDescription`, `BoxAlignment`); shown
  in the popup, `PurposeSection`) - and **the short description reads "Other technical details" wherever a person reads it** (owner request,
  2026-11-09; `BoardWorkbookSchema.DescriptionHeading`, the table's heading by `HeadingOf` - its stored names, `description` and the Excel
  header, stay); the short description with its counter to `ShortDescriptionLimit` and, past it, a warning in words right under the box, the counter
  beside it (owner reports, 2026-11-03: the counter's color was not seen, and 2026-11-04; `ComponentPaneWording.DescriptionTooLong`) - repair notes went on 2026-11-02, owner request: "no need for
  it", everywhere, as no released CRT ever read them). **"This data is different per region" tells the fields apart, never the board
  label** (owner report, 2026-11-04: typed "C1 PAL", then "C1 NTSC", and both read "C1 NTSC"): a label names ONE component, what every row of it is filed under,
  so renaming goes for every region and `LabelInEveryRegion` says so under the box while ticked - two labels are two components, one per
  region, by "Add component"'s "Applies to". Then Pinout (the pins,
  "Add the N pins of DIP-40" from `ComponentVocabulary.PinCountOf`, the case drawn from above -
  `PinoutDrawing` in `Controls/`, the popup draws it too; every position `LogicChipGeometry`'s for a DIP, `PinoutGeometry`'s for a single
  row), oscilloscope baselines, pictures, replacement parts,
  files and links. **Every change is a
  transform of the draft held in memory** (`ComponentPaneEdits` - the component AS SHOWN, the region
  CRT shows by the component list's rule; the other region's rows and every other component's are
  carried across in place; a change that changes nothing returns the SAME board, so no step): a box
  when it is left, Enter pressed or typing paused a second, a row when its box is left or its list
  picked - each one named step (`DraftStepWording.ComponentField`/`ComponentPins`/...). **The pane
  saves the draft itself** a second later, off the UI thread, as the table does; the header says
  only "Could not save". **Another change lands on top of what the pane holds** (ChangeComing
  commits it first) and the pane reads the component again after any change but its OWN EDIT - an
  undo or redo carries the mark of the step it moves, the pane's own included (`IsOwnEdit`). A drop-down
  list's empty write is never a clear (`ComponentPanePinRow.Direction`). **A row's label in other
  capitals is no change** (code review, 2026-10-26: compared exactly, every commit rewrote a component's
  "u8" links, pins and replacements under "U8"); a real change keeps the spelling they use. Closing, another board,
  opening the table and leaving the tab hand over and save; submitting, managing files, quitting and
  installing an update save first and ask only when that fails (`SaveDraftEditorsNowAsync`,
  `SettleTableEditsAsync` - the prompt is said of the draft, not the table); a discard or a retirement
  lets go WITHOUT saving (`ComponentPane.Forget`). **Quitting saves EVERY draft held in memory with a
  change not saved** (`TabDrafts.OtherUnsavedDrafts`, the current drafts folder's) - a save the pane
  started as it closed can fail, and only an open pane or table was asked about. **Nothing reads the
  draft's file while the pane's close-save replaces it**: closing refreshes from memory and the row
  follows the save (`OnComponentPaneSaved`); opening the table awaits `ComponentPane.LastSave`, under
  the BusyOverlay. **Submit and "Manage files" save the draft held in memory itself too** - a change
  neither the table nor the pane shows (a close-save refused, the header's Undo with nothing open) was
  left out of the submission (code review, 2026-10-26; `SettleTableEditsAsync` - only that board's
  draft is saved, asked about or discarded). **The pane takes the session's `Changed` on the UI thread**
  (`OnSessionChanged` posts itself there, as the table does): a direct write (`WriteFileDirectly` - the
  KiCad data window's Remove) raises it on the pool, and the pane threw.
  **Oscilloscope baselines ("Scope baselines" on screen until 2026-11-02, owner request - the stored names stay: the "Scope
  baseline/" folder, the board file's `scopeBaselines`, the "Scope measurements" category), pictures and files are the pane's
  too** (slice 3b, 2026-10-26; `ComponentPane.Files.cs`, the rows `ComponentPaneEdits.BaselinesOf`/`PicturesOf`/`AllFilesOf` - one
  "Component images" list told apart by `ComponentImageKinds`): **a file added is copied in under a
  name of the board's own and the draft SAVED at once** (`ComponentPaneFileNames` - its kind's usual
  folder, never a name the board has, which it would replace for every row; a baseline named
  `<label>_<pin>_<signal>` as the published ones), so no undo leaves a file lying uncited. **A row is a
  baseline by its PIN alone** (`ComponentImageKinds`; owner request, 2026-11-02: "there is no requirement that one of T/DIV or
  V/DIV or Trigger level must be set" - measured that day, all 33,390 shipped rows with a pin have one too, so no published
  row changed kind) **and needs its pin, its signal name and an image** (`ComponentPaneWording.BaselineProblem`, and the error
  `baseline.required_empty` on the table and the server): a new one waits in its panel until it has them, and an edit that would
  take one away is held back - the draft keeps it as it was, the reason under it. **A new one's signal name comes with its pin**
  (owner request, 2026-11-02; `KiCadComponentPins.NameOfPin`, the pinout's, else the board's KiCad data's; `FollowNewBaselinePin`
  never over a name typed). T/DIV and V/DIV are `ComponentVocabulary`'s
  1-2-5 steps spelt as the data spells them ("50us", "1V"). **"Capture from my oscilloscope" is GONE**
  (owner request, 2026-11-20: "Remove the button named "Capture from my oscilloscope"" - the page's and the
  new baseline's panel's): an oscilloscope's screen goes into a baseline only through "Capture from
  oscilloscope pin-by-pin" and a row's "Capture again" (below), offered while the Oscilloscope tab has a
  session (`TabDrafts.UseScope`/`ShowScopeConnected`, from Main with the popups'). A capture waits until
  it is in the draft in the user's OWN app data folder (`AppConfig.ScopeCaptureWaitFolder` - never the
  shared temporary one, where another account could swap it). Thumbnails decode small on the pool and are
  never disposed by hand (one still drawn takes the render thread down). **How the board's baselines were measured is its board files of the category
  "Scope measurements"** (owner decision, 2026-10-26: "Do what you recommend" - the live trees already
  keep it so, five boards with "Introduction to ... scope measurements" texts; NO board field, no wire
  or server change; `ScopeMeasurementFiles`): linked above a component's baselines in the pane and
  under a baseline in the popup, edited under Files like any board file.
  **"CAPTURE FROM OSCILLOSCOPE PIN-BY-PIN" GOES ROUND A COMPONENT'S PINS WITH THE OSCILLOSCOPE, IN A WINDOW OF ITS OWN** (owner
  requests, 2026-11-18: "how I easily can take an entire oscilloscope baseline in one go - e.g. for updating it", "Maybe the user
  can easily select the pins in scope?", each pin its own undo step, the settings read back what the baseline stores; and
  2026-11-20: "open this in a new window (remember size and position) ... more easy to see which images I have capture (and quickly
  navigate back to it to see it again), and then what it the next pin I should do"; "Capture pin by pin" in the pane until then;
  `BaselineCaptureWindow`, opened and closed by `ComponentPane.BaselineRun.cs`, every rule of pins, steps and going round them CRT.Data's
  `BaselineRunPins`). **TWO WINDOWS SINCE 2026-12-05: THE PAGE CHOOSES, THE VIRTUAL OSCILLOSCOPE CAPTURES** (owner requests: "I do not
  want this page to be able to control the oscilloscope - instead the controlling should only happen in the "virtual oscilloscope"
  window ... this page will serve as a selector for which pins to query and the mode the capture should be done in"; `BaselineRunWindow`,
  opened by `OpenRunWindow` - the capture button, Enter on the page, a recording's picture clicked). **"Capture as" - "Image capture" |
  "Deep capture", in that order - is the VIRTUAL OSCILLOSCOPE'S, at its top beside "Capture"** (owner requests, 2026-12-06: framed over the
  page's pins that morning, then "it needs to be selectable inside the virtual oscilloscope window, and then its output depends on that";
  asked, "Only in the virtual oscilloscope"; `UseCaptureMode`, kept by the pane as `CaptureDeep` for the run; a round going stops). **Framed
  over the pins: "ENTER to start each capture", and "Capture baseline for pin [4]" / "Capture baseline for [12] pins", the number bold**
  (owner request, 2026-12-08 - `BoldRuns`, the button's words a TextBlock of their own, `RunButtonText`; "Capture as" in plain type the
  same day: "Do not bold the text "Capture as"")
  (owner request, 2026-12-06: "If more than one pin is selected, then have the button name as "Capture baseline for [12] pins" ... If no
  pin is selected then disable this capture button"; `ComponentPaneWording.CaptureBaselineFor`, `RoundTargets`): the pins CHECKED, else
  the line SELECTED - a line or its thumbnail clicked, which checks nothing and opens nothing - greyed out with neither or with no
  oscilloscope, "Stop capturing" while a round goes. ("Start automatic run", "ENTER to start capture" and "Open virtual oscilloscope"
  until that day.) **NOTHING IS SELECTED OR CHECKED AS IT OPENS** (owner request, 2026-12-05: "select "No pins" as default"), so the
  button's rule holds; "Capture again" selects its baseline's line. The screen, "Capture", the controls and EVERY KEY THAT SETS THE
  OSCILLOSCOPE are the virtual oscilloscope's (`OnWindowKeyDown`'s `onScope`); **the page's keys**: Enter the capture button (in a box,
  the fields into the draft), Left and Right the pin before and after (`GoBy` - among the checked, else any), Escape stops a round, then
  closes. Every capture waits under the virtual oscilloscope's own `BusyOverlay` (`WaitHost`). **The oscilloscope is set for a pin only
  while the virtual oscilloscope is open** (`SetScopeFor`), and with "Image capture" alone. Both titles say whether the oscilloscope is
  connected (`ScopeFormatting.BuildOscilloscopeWindowTitle`). **The live screen and a round by the probe go with the model's deep
  capture values** (`IsLiveOffered`), in either way of capturing; without them "Deep capture" is greyed out (`RunNoDeepCapture`) and the
  virtual oscilloscope shows an image capture's picture, or why there is none (`VirtualScopeWording.NoLiveScreen`). **The page**: the
  case (`PinoutDrawing.ShowChosen` frames the pins checked and those captured, `MarkPin` the one shown), a line per baseline of each pin
  - a pin with none one line, a new baseline - with its checkbox, thumbnail, settings and state (`ComponentPaneWording.RunTargetState`),
  and four quick picks, **in the owner's order: "Pins with a baseline", "Pins without a baseline", "No pins", "All pins"** (owner
  request, 2026-12-06) - **none leaving a ground, supply or unconnected pin out** (owner report, 2026-11-18: "also those pins should be
  measured") **and each going to the first pin it checks** (owner request, 2026-11-20; "No pins" leaves the pin shown) - a checkbox, or a
  pin clicked on the case. **A CAPTURE WAITS TO BE SET AS THE PIN'S BASELINE** (owner request, 2026-12-10: "do not set a new baseline
  image until the user click this "Set as baseline" ... Until this is clicked then I want to see the old baseline image as-is"; asked,
  "Waits, not in the draft"; `BaselineCaptureWindow.Waiting.cs`, `BaselineCaptureTarget.Waiting`): Enter or "Capture" in the virtual
  oscilloscope takes the pin shown (`CaptureCurrentAsync`) into the user's own folder (`ScopeCaptureFiles`), its line saying "Captured -
  not set as baseline yet", the screen showing it under the same words, not green, and the draft - and so "Current and active baseline"
  beside the screen and the page's picture - keeping the baseline it had; captured again, the new one waits in its place. **"Set view as
  baseline" puts it in** ("Set as baseline" for an image capture), a deep capture with the view on the screen - ONE step, saved, which
  "Undo" takes back; one that cannot go in waits on, why said. A round goes on from a waiting capture as from any. A new pin needs its
  signal name first (`RunNeedsName`). **A T/DIV, V/DIV or trigger level typed while one waits is the capture's** (code review loop,
  2026-12-11): kept as it is set (`BaselineCaptureTarget.WithSettingsTyped`), put back in the old baseline as it is thrown away
  (`PutBackSettingsTyped`, one step) - but the old baseline's own view set ("Set view as baseline" on it replayed) is the baseline's, the
  settings it gives no longer typed (`BaselineChangedOnItsOwn`). **Nothing is taken, looked at or put in while the question is asked**
  (`NothingUnderWayAsync`) - asked by the pane, a round pauses under it and goes on once answered, a capture still under way waited for
  and said so (`RunAskedWhenDone`); asked as the window closes, the round stops first - and nothing opens the virtual oscilloscope while an
  update downloads, "Capture into collection" neither (`CollectionContext.RefusesVirtualScope`). (From 2026-12-06 until then every capture went into the draft at once; from 2026-11-20 to 2026-12-06
  a capture waited for "Accept and continue to next pin" - this is that rule back, with the view chosen as the button.) **Closed by hand
  with captures waiting it asks** (`CapturesWaitingWindow`: "Set all as baselines", "Throw them away", "Cancel") - "Close capturing",
  Escape, the title bar, the virtual oscilloscope opened by itself closed, its popup closed, and CRT quitting, which goes on once answered
  (`AsksBeforeClosing` - the owner's close made again). **And they hold the pane on their component** (code review, 2026-11-22's rule,
  back: `ComponentPane.KeepsWaitingCaptures`, in `KeepsItselfOpen`): another component, part, "Table", "Clear", several picked, a region
  picked (`TabDrafts.KeepsRegionShown`, the region they were taken in excepted), installing an update (`Main.ConfirmLeavingTablesAsync`) and
  "Capture new baseline" on a popup (`BaselineCaptureOpening.Held`) are refused, the window brought to the front asking the same - "Edit
  component" on the very component shown replaces nothing and asks nothing. Another board shown, the draft let go of, the component gone or
  an edit taking its region away cannot be called off: the window closes and they are thrown away, each named in the log (WARN).
  **The pin shown's ONE picture, the strip over it saying "Baseline image" or "Baseline capture"** (a deep capture's recording; owner
  request, 2026-12-06: "it needs to be clear if the image is a "Baseline image" or a "Baseline capture""; asked, by kind;
  `ComponentPaneWording.PictureKind`), green once captured here, each strip rounded as the inside of its frame (its radius less the
  frame's edge - square, it covered the frame's curve); **POINTED AT, a recording replays IN it as its view is set** (owner request, the
  same day: "when hovering that larger image ... do replay it, as seen with the baseline data values"; `RecordingHoverReplay`); clicked,
  in the virtual oscilloscope, any other picture large (`OpenShownPicture`). **ITS FIELDS ARE CHANGED THERE** (owner request,
  2026-12-06: "I need to be able to overwrite all values manually - or at least these fields: Signal name, Expected reading, Machine
  state, Note, T/DIV (only if capture is "image") ... Applies to (which should be renamed to "Region")"): the pane's own baseline row,
  bound, into the draft as a box is left or Enter pressed in one (`ComponentPane.CommitBaselineEdits`, POSTED at Background, so a pick
  from a box's own list has reached it first) - **a baseline moved to another region goes from the page AND its line from the window**
  (`LetGoOfRowsOfOtherRegions` follows the window; 2026-12-06: it kept the line, and its next capture went into a row the page no longer
  had); a deep capture's T/DIV, V/DIV and trigger level are its view's, shown and not typed (`RecordingSettingsFromView`). **The fields
  stand in a table, names in a column, values lined up beside them, BOLD** (owner requests, 2026-11-20: "I want the value to be the
  important one here", "align the values"; `ComponentPaneWording.RunFacts`, placed once by `BaselineCaptureWindow.FactPlaces` - the pin's
  down the left, the oscilloscope's settings and Region down the right - in a grid whose rows and columns are the markup's). **The picture
  takes the height the rest leaves** (owner request, 2026-11-20: "use the full height"; a `*` row). **Every picture is clicked to see it
  large** in the worklogs' zooming viewer (`WorklogPhotoViewerWindow`, which takes a picture in memory too), its settings each NAMED under
  it, **the values bold** ("T/DIV: **100us** | V/DIV: **2V** | Trigger level: **1V**", owner request, 2026-11-20;
  `ComponentPaneWording.RunSettingsNamed`, a note with formatting written by `RichNote.Serialize`, so a "*" in a value stays a character),
  and **it goes at a click outside it** as at Escape and "Close" (`WorklogPhotoViewerWindow.ClosesWhenLeft` - on its Deactivated, so it
  is SHOWN beside the window, never a dialog, which refuses that click; the worklogs' viewers keep their dialog). **"Click to see it
  larger" FOLLOWS THE POINTER over a picture** (owner request, 2026-11-20: "have the hover/helper text follow the mouse") - drawn in the
  `HintLayer` of the window it is in (the virtual oscilloscope has one for its baseline's picture), beside the pointer and clear of it
  (`PointerHintGeometry`), taking no click: NEVER a tooltip, whose own window under the pointer takes the next click (the tooltip rule
  below). **"Close capturing" stands in a bar of its own at the foot of the column**, wherever the rest moves (owner request, 2026-11-20:
  "it can jump up and down, depending if it has image or not"). **THE VIRTUAL OSCILLOSCOPE'S KEYS ARE THE OWNER'S LIST, along its foot**
  (owner request, 2026-12-06: "Enter: Capture the pin   Arrow Up/Down Adjust trigger level ..."; `ComponentPaneWording.RunKeys`): Enter
  captures the pin, Up/Down the trigger level, numpad +/- the time per division, numpad 1/2 1V or 2V a division, Left/Right the pin
  before and after - and numpad "." "*" "/" (clear statistics, single, run) ONLY with "Image capture", whose screen they are of, listed
  only then. The number keys to a pin and Space to the first went that day ("remove the option to go directly to a pin number by pressing
  0-9. Remove "Space" functionality"); Space on a line's checkbox checks it. In a text box only Enter and Escape are the window's.
  **Its size, position and maximized state are kept** (`UserSettings.BaselineCaptureWindowPlace`, handed in by `TabDrafts.Initialize` as
  `CaptureWindowPlace`/`RememberCaptureWindowPlace` - a test's window keeps none; a place on no screen opens over CRT's window). **The
  oscilloscope gone, the window STAYS and says so** - nothing captured or sent - and back, it is set for the pin shown. **ITS LINES FOLLOW
  THE DRAFT, EVERY RULE CRT.Data's `BaselineRunPins.Follow`** (code reviews, 2026-11-21): the pane's baselines read again (an Undo,
  another editor) or changed in the pane (a baseline, a pin, its region or the package), each line finds its baseline ONE-TO-ONE and of
  its own pin - by file, the file it started from, then its very pin text and signal name - an Undo of a capture takes the line back (a
  Redo captures it again), a baseline with no line gets one, and a baseline with no image is a line of its own captured into it. **A
  capture goes in only while its component and row are still the pane's** (else taken back, `RunCaptureNotPut`; a test changes the draft
  under it at `ComponentPane.FilesCopiedForTests` - a `Post` from the capture's own callback ran before or after the put, by luck), the
  component gone or several picked closing the window. **Nothing moves to another pin while a capture is taken or put in** (`IsBusy` - by
  key or mouse; the wait for the oscilloscope to be set is under the window's "please wait" too), **and Enter in the virtual oscilloscope
  is the capture wherever its keyboard is** - the footswitch's key, a click leaving the keyboard on a button. **However the window ends,
  the oscilloscope is put back as the round found it** (2026-12-06: the owner's DS2202A was left at a memory depth of 1.4M, its screen
  "ghosting" - the put-back started as the window closed with CRT, and nothing waited for it): at a round's end, as the window closes, and
  before CRT quits or an update restarts it (`Main.PutOscilloscopeBackAsync` - `TabOscilloscope.HoldsDeepRun`/`PutBackDeepRunAsync`,
  waited for at most 15 s) - **a single deep capture and "Test deep capture" under way too**, called off at their next exchange and
  waited for (code review, 2026-12-07: only a round was). **"Test deep capture" may take the session's limit plus
  `DeepMemoryReader.MostFillSeconds`** - at a slow time base the memory takes longer than other work to fill. **The page's buttons and the panels they open stand OVER the baselines** (owner request: "they will be
  hidden if it has any capture"), and **while no oscilloscope is connected a notice says what one offers there** (owner: "I at first
  thought it was not implemented"; `ComponentPaneWording.ScopeHint`, naming the "Configuration" setting while the tab is turned off).
  **Every capture is the pane's, in two halves - `TakeCaptureAsync` (the screen or the memory) and `PutCaptureAsync` (into the draft) -
  and READS T/DIV, V/DIV AND THE TRIGGER LEVEL BACK** (each only when its model has the Read command: a palette with no command text ENDS
  THE SESSION; `TabOscilloscope.Baselines.cs`), written as the data spells them (`BaselineSettingWords`: "50us", "500mV", "0.75V"), a
  value not answered leaving the row's as it was. **"Capture again" on a baseline OPENS THE WINDOW ON ITS PIN AND CAPTURES THERE** (owner
  request, 2026-11-20: "this button should open the "Capture from oscilloscope pin-by-pin" window and go to that pin and capture the
  image from scope ... better than just do an instant-capture"; `ComponentPane.CaptureAgainInWindowAsync`,
  `BaselineCaptureWindow.GoToBaseline`) - the oscilloscope set as it was measured, the capture waiting to be set as every capture does. **AND
  "CAPTURE NEW BASELINE" ON THE COMPONENT INFO WINDOW DOES THE SAME FOR THE BASELINE IT SHOWS** (owner request, 2026-12-06: "I do want the
  possibility to capture both a new baseline and I want to be able to capture also a baseline into the web collection ... There must be a
  button for it, so it is possible to know what to do"; `ComponentInfoWindow.CaptureButtons.cs`, `Main.CaptureBaselineAsync` ->
  `TabDrafts.CaptureBaselineAsync` -> `ComponentPane.CaptureBaselineOfAsync`): beside "Edit component" and offered with it, while the
  "Oscilloscope" tab is turned on. **"Capture new baseline for pin [15]", the number bold, pressable only while a baseline of a pin is
  shown and the oscilloscope has a session** (owner requests, 2026-12-08: the label, and "disable it, if this is not on a pin" - its words a
  TextBlock of their own bound to the template presenter's Foreground, so they grey out with it; "Collect captures into", its words too,
  greyed out off a pin the same way, `CaptureNeedsPinTip`). **THE POPUP STAYS AND THE VIRTUAL OSCILLOSCOPE OPENS ALONE OVER IT** (owner
  request, 2026-12-08: "you should rather see the "virtual oscilloscope" as its own individual window, that can be called from multiple
  places ... when I close the virtual oscilloscope, then it returns to the same places as from where it was called" - the popup went and
  the "Contribute" tab's capture page opened until then): the component opened in the "Contribute" tab's pane behind, that tab NOT shown,
  `ComponentPane.OpenVirtualScopeOn` -> `BaselineCaptureWindow.OpenAloneOver(popup)` (`IsVirtualScopeAlone` - its page never shown, its
  Ended raised once by `LetGo`), on the baseline the popup showed (found by its pin and its image, `ComponentImageKinds.ImageSourceOf`; else
  on its pin, `GoToPin(pin, pickIt: false)`), every capture waiting to be set as always; it goes with the popup - asking first while a
  capture waits, the popup's close made again once answered. **Closed after a capture set as a baseline, the popup shows the component as the draft now has it, on the same image of the pin** (`Main.ShowCapturedInPopupAsync` - the
  pane saved, the board on screen read again, `FillComponentInfoPopup` once that load is in, `ImagePlaceShown`/`ShowImagePlaceNext`: the
  pin and which of its images, by count). A label the draft does not have opens nothing (`TabDrafts.CaptureBaselineAsync` asks
  `BoardForList` first), and what opens nothing says why on the "Something went wrong" card (`BaselineCaptureNotOpened`).
  **THE POPUP SAYS WHETHER A PIN'S IMAGE IS A "Deep capture" OR AN "Image", AND REPLAYS A DEEP CAPTURE IN ITS PLACE** (owner request,
  2026-12-08: "I want to clearly differentiate and see if the pin image I am viewing is a "Deep capture" or just a normal "Image" ...
  I want to see the virtual scope where the large image is"; `ComponentInfoWindow.Replay.cs`): a badge first in the image's top right
  corner (`ComponentPopupContent.KindOf` - a baseline with a recording is a deep capture whether or not the recording is here; none for a
  picture of no pin), black and yellow for a deep capture, plain for an image (`ComponentPopup_DeepCapture_*`, `ComponentPopup_ImageKind_*`);
  a deep capture whose recording is on this computer replayed in a `ScopeReplayPanel` where the image stood, from its thumbnail's view,
  **STARTED PAUSED** (owner request, the same day: "always start paused - then the user can either click "Play" or with mouseclick in
  image, to play it"; `ScopeReplayPanel.StartsPaused`), the T/DIV, V/DIV and trigger badges gone while it is (its screen says them).
  **It changes nothing of the board** - no "Set view as thumbnail" (`OffersThumbnail`), the board is changed in the "Contribute" tab and the
  virtual oscilloscope - **BUT IT SETS THE OSCILLOSCOPE AS IT IS TURNED, while "Synchronize oscilloscope" is checked** (owner requests, the
  same day: "when I change a setting on the virtual scope, I want it to sync that change to my oscilloscope also, so it is aligned", "only
  do sync the oscilloscope, for the "advanced deep capture" stuff, if it has passed the deep capture test", "for the simple SCPI commands,
  then it should be synced - like T/DIV etc."; every rule `ScopeViewChange`): what changed since it last set it - T/DIV, V/DIV and an
  edge's level always, through `IBaselineScope.ApplyAsync`, the model's own commands; what it triggers on (a pulse's level with it) and
  the 0V position - in volts, so again with every V/DIV - only while `IBaselineScope.DeepCapture` is offered, "Test deep capture" passed;
  a move in time nothing. Turned by the model's own steps (`ScopeReplayPanel.Model`), the latest view winning over one not sent yet, a
  recording started sending nothing (`ViewChanged` is never raised by `Play`). A press on it is its own - the window's left press (the
  first image) steps aside (`IsOnReplay`) - and Up, Down and numpad +/- are its keys; the digits, Left and Right stay the window's.
  **THE WHEEL GOES TO ANOTHER IMAGE ANYWHERE IN THE LEFT PANEL BUT ON THE IMAGE ITSELF OR A DEEP CAPTURE'S SCREEN** (owner request, the
  same day: "make the mousewheel scroll thumbnails, whenever the mouse cursor is not hovering the exact image or deep scan (only in the
  left-side panel)"; `OnLeftPanelPointerWheelChanged`): the replay's screen zooms it (`IsPointerOnReplayScreen` - not its buttons or
  line), and "Mousewheel will zoom image" zooms only with the pointer on the image as drawn (`IsPointerOnImage` - its frame, which fits
  the picture, in its own coordinates so through zoom and move, inside the area that clips it); the room round them, the badges' corner
  and the thumbnails go to the image before or after. The whole image area zoomed, and the replay's whole panel was its own, until then.
  ("Mousewheel will zoom image" may go, its zoom always on - the owner is considering it.) **The replay's line has a row of its own, what the mouse does beside the buttons on two lines
  at most** (owner report, the same day: the line was cut short beside the hint; wrapped word by word in a narrow popup, the hint then took
  all the screen's height). ("Show larger", a window of its own, came and went the same day - owner request: "I think this is not
  required".) **And on the "Contribute" tab, "Open in virtual oscilloscope"
  on a baseline whose recording is here opens the virtual oscilloscope alone over CRT's window, replaying it, WITH OR WITHOUT AN
  OSCILLOSCOPE** (owner request, the same day: "when the oscilloscope is not connected (powered off), then I want the possibility to see
  the virtual oscilloscope and edit the baseline image, if the data is already deep capture"; `ComponentPane.OpenBaselineInVirtualScopeAsync`,
  the row's `IsRecordingHere` set as its thumbnail is drawn): "Set view as baseline" there is a step of the draft; from the baseline
  replayed, "Show capture" is offered only with something behind it to show. **The
  pane and the window reach the oscilloscope only through `IBaselineScope`** (the "Oscilloscope" tab implements it; a test hands
  `FakeBaselineScope`) - never a delegate of their own beside it; the popup's collection capture is handed the same
  (`CollectionContext.Scope`).
  **The component as a whole is the pane's too; the component editor's window is GONE** (slice 3c,
  2026-10-26; `ComponentPane.Whole.cs` - the plan: "The 2,200-line component editor is replaced, not
  adapted"). **"Add component" opens the pane's form** (`TabDrafts.AddComponentAsync` ->
  `ComponentPane.ShowNew`): the board label, "Applies to" only on a board with regions - "All regions", "PAL", "NTSC", the list every
  row has (owner request, 2026-11-04; `AppliesToChoices`) - and the
  category; nothing goes into the draft until "Add component" there, then ONE step
  (`ComponentPaneEdits.WithNewComponent` - placed by `ComponentPlacement`; a label the board has in ANY
  region refused with the reason, `ContributionPackaging.ValidateNewComponent`; a category needed since 2026-11-01). **A component of one region opened while CRT shows the
  other is worked on in its own region** (`ShowComponent` - else every section read back empty and each
  commit filed its rows again). **"Delete component"** is `ComponentBoardWriter.ApplyComponentDelete` -
  every row, every region - as ONE step, and "Bring [U8] back" undoes it while it is the latest step.
  **"Show on board"** (enabled only for a component with a highlight, `IsMarkedOnAPicture`) saves the
  pane, then `Main.ShowComponentOnBoard`: the Schematics tab with ONLY that component selected
  (`TabSchematics.ShowOnlyComponent`) - when the pane's saves left the board on screen behind, it is
  read again first and selected once that load has its highlights (`ShowComponentAskedForAfterLoad`),
  the catch-up handed over so leaving the tab reads nothing again. **There a bar offers "Back to
  Contribute"** (owner request, 2026-10-29; a net lit up offers it too - `Main.OfferBackToContribute`,
  `TabSchematics.ShowBackToContribute`), **A `ReturnBar` - white, a 2px black dashed frame - AS THE PICTURE TOOL'S BAR IS:
  every bar taking a person back to the Contribute tab looks the same** (owner request, 2026-11-11: "This panel should be identical
  everywhere ... lightgrey background with 2px black dashed border", then white in place of the lightgray; `Controls/ReturnBar`, colors `ReturnBar_*` in neither theme -
  Khaki until then; a new such bar is a ReturnBar too): the pane is still open where it was. It goes once the Contribute
  tab is shown again, another board is shown (the same board read again keeps it), or a picture tool
  starts (whose own end goes back); a tool's bar takes its place while up. **"Preview component info popup"** opens the popup
  on the draft AS HELD IN MEMORY with the draft's folder whatever "view boards as officially published"
  says (`Main.OpenComponentPreview` -> `ShowComponentInfoPopup`, the popups' one path). **The popup and
  the Overview show the new data**: the package on the category line,
  the pinout (drawn, and every pin with name and direction BESIDE it, under it only when the popup is too narrow - of the
  region shown; owner request, 2026-11-01: **a pin of either lights up under the pointer and a click goes to its first image**,
  `PinoutDrawing.PinsCanBePicked`, `ComponentInfoWindow.GoToPin`, `ComponentPopupContent.FirstImageOfPin`; a drawing takes the
  pointer only where it draws, so it fills itself with Transparent; owner request, 2026-11-02: **the pin of the image shown stays
  lit on both**, `ShowViewedPin`, `PinoutDrawing.MarkPin` - `HoverPin` for the pointer in the list; owner request, 2026-11-09:
  **the pin under the pointer is lit on BOTH, whichever it is on** - the chip's case and a part drawn as it looks raise
  `PinHovered` for the POINTER alone, never for `HoverPin`, or the two would answer each other; the row's `IsPointedAt` - and
  **last, each pin's "Expected oscilloscope reading"**, its heading on three lines, from its baselines in the region shown,
  readings that differ a line each with what the pin says beside its number, "Pulsing [64K]" (`ComponentPopupContent.ReadingOf`);
  **every column as wide as its longest text, the same 20 after each** (owner request, 2026-11-09 - the space "Pin" had in its
  36 wide column; `PinTableGeometry`, `ComponentInfoWindow.PinList.cs`): Auto columns sharing their widths, a `PinCell` style's
  margin, and only when the room is short do Signal, Net name and the reading wrap - widest first, none below its widest word
  unless not even the words fit, when they break down to `PinTableGeometry.Narrowest` - to widths put in resources their MaxWidth reads (rows made again as a pin is pointed at take them too); the list stands beside
  the drawing only when it fits there whole), replacement parts,
  a baseline's machine state (`ComponentPopupContent`); the Overview has a Package column and
  its Notes are the first image's note (`OverviewHtmlBuilder.BuildRows`). **"Show pinout in its own window when the component info window would scroll"** (owner's choice of words, 2026-11-09 - "Detach pinout image in component info popup", then "... window", until then; right under "Open multiple component info windows" since)
  (owner request, 2026-11-07; `ComponentInfoWindow.Pinout.cs`) moves the popup's pinout section into a window of its own,
  its place one for all and **its size what the pinout takes** (owner request, 2026-11-17: "auto-size, so it will show all the info, and not
  being way too big or small ... always start the window in the last top-left X/Y position"; `ComponentPinoutWindow.FitToContent`, measured by
  the popup's `PinoutSizeWithin` - the pin list beside the drawing when the screen has the room, the window fitted again at every component or
  region shown, within the room right of and under its place; 870x960 the first time and the size left, saved, until then) - **only when the popup has no room for it** (owner request,
  2026-11-09: "if no vertical scrolling will be implied with this info inside of component info popup, then you will not open
  a new window"; `PinoutFitsInPopup`): measured before a window opens, the popup's other sections, the pinout at the popup's
  width and the TALLEST image note and baseline section among the component's images (so the pins stay in sight on every
  image; measured apart, and of each only the `MeasuredAtMost` (3) wordings with the most lines and characters - forty
  baselines with notes of their own cost 135 ms a click, measured), against the info column's room; decided when a component
  or region is shown, the popup opens or the setting is ticked - never while images are gone through or the popup is
  resized. **A component shown is decided once Main is done with the popup** (`FollowPinoutDetachmentSoon`, posted at Normal,
  above Render; code review, 2026-11-09): Main calls `OfferEdit` and `UpdateOscilloscopeSessionTitleState` after
  `SetComponent`, and "Edit component" takes room from the title row - a test asserting on the window right after
  `SetComponent` runs `Dispatcher.UIThread.RunJobs(DispatcherPriority.Normal)` first. **A section is measured AFRESH**
  (`MeasuredAfresh`, every part invalidated): Avalonia keeps a control's measure while only something inside it changed, and
  a note section with a new note measured at the same width kept its old height. **The section is taken out at once and put in only after the window
  it left has had its layout** (`PlaceSectionAfterLayoutOf`; owner report, 2026-11-07: CRT ended on "Attempt to call
  InvalidateArrange on wrong LayoutManager") - Avalonia keeps a control queued for the old window's layout, and arranging it
  there once it stands in another throws. **A resistor's color bands are drawn
  IN THE PINOUT'S PLACE, read off its value** (owner requests, 2026-11-07, after the owner's own hand-made picture - under the pinout
  until 2026-11-09: "should be in the pinout instead (like the other components you are drawing, including the explanation of colors";
  `Controls/ResistorPicture` - the drawing, the value and the colors in words - the popup's `InfoResistorPicture` in the pinout, so it
  detaches with it, and the pane's `PinoutResistorPicture` on "Pinout", never for several; **UNDER the pin list, never beside it**
  (owner request, 2026-11-09: "I want the pinout table to be shown first and then the image and explanation afterwards" - the grids'
  second row, `ComponentInfoWindow.PlacePinList` putting the list across the first);
  the rule `ResistorColorCode`, every position `ResistorBandsGeometry`, the drawing `ResistorBandsDrawing` - a part lying on
  the page since 2026-11-08, owner request "more real": a soft shadow, round metal leads, the body and its bands shaded as a
  cylinder, the narrower middle over its own height):
  the values as the published data writes them ("560Ω", "4K7Ω", "1.5KΩ 1/4W 5%" - 116 spellings measured),
  **and a number alone, "100", "3.3k", "100 K", as KiCad data writes them** (owner request, 2026-11-07 - only a
  "Resistor" gets bands, so its number is ohms; nothing but a rating and tolerance may follow it),
  four bands, five for 2% or closer or a value two digits cannot say, a pill under each band, the value
  ("8.2K Ω 5%", owner request, 2026-11-07), its power rating and each band's color in words ("Colors:", a swatch
  each, the tolerance's last) under it. **A wrong picture is worse than none**: a resistor pack ("RP", "Resistor
  pack" - printed with a number code), a trimmer, an array or network, "wire", "N/A", a lower-case "m" and a
  tolerance no band stands for draw nothing. The colors are IEC 60062's, the same in both themes.
  **An axial ceramic capacitor is drawn the same way, its bands AS THE OWNER READ THEM ON HIS OWN 250407** (owner request,
  2026-11-09: "since that has color rings, would it then be possible to show and translate those also, just alike a
  resistor?"; asked: "Every axial ceramic", a band the data does not say "Show it as not known"; `CapacitorColorCode`, shown
  by `ResistorPicture`, `PartPicture.IsAxialCeramicCapacitor` - whose plain tube it then replaces): C23 "360pF 50V 10%" is
  orange | blue | brown | silver | silver, C36 "20pF 50V" red | black | black | gold | white - FIVE bands: two digits, the
  multiplier in pF and the tolerance in the RESISTOR'S colors (brown 1%, red 2%, gold 5%, silver 10%), then a fifth that
  differs from part to part (both are 50 V, so no voltage - most likely the temperature coefficient). **A band the data does
  not say is drawn as a dashed outline, `Band.Unknown`, never guessed**: the fifth always (`BandKind.Extra`), the tolerance
  when none is typed; a line under the colors says so (`NoteOf`). **Do not go back to the ceramic capacitor code** (a
  temperature band FIRST, green 5%, white 10%): the first version read the board's photo so, and the owner's parts proved
  it wrong - read digits first, the photo is 51 pF, the board's C38. Only what is certain: 10 pF or more, two digits, black
  x1 to yellow x10 nF, a typed tolerance with a color - else the plain tube with its printed code. A light-green body, as
  the photo's; the voltage where a resistor's power rating stands. 26 rows on the published boards (VIC-20 324003's eight
  100 nF "Ceramic Axial" among them).
  **The other leaded parts are drawn as they look, in the same style** (owner request, 2026-11-09: "could you also draw an axial
  and radial electrolytic capacitor in same style... and a disc capacitor ... And how about transistors? And diodes? Actually all
  of the current components for all boards"; the rule `PartPicture`, every position `PartPictureGeometry`, the drawing
  `Controls/PartPictureDrawing` - the popup's `InfoPartDrawing` in the case's place, and the pane's `PinoutPartDrawing`, never for
  several): radial electrolytics with their minus stripe and the PLUS leg the longer, axial ones with NO minus band but the groove pressed
  round the can by the plus end, its outline pinched (owner requests, 2026-11-09: "its "plus" leg is longer"; "I have only seen capacitors
  with an "indention ring" at the plus-side"), a disc FLAT and matte with its edge showing - never a shiny ball (owner report, 2026-11-09:
  "looks more like a round bubble") - dipped and axial capacitors, DO-35/DO-41 diodes with the
  cathode band, **their leads named "Cathode" and "Anode" in full, in English, whatever the data abbreviates them to** ("K", "KATODE";
  owner request, 2026-11-09 - a capacitor's typed names stay as typed), a TO-92 seen from its flat side and a little above, the D of its
  top over its face, its thin legs leaving the case together and bending out (owner request, 2026-11-09: "it does not look like a
  transistor"; `PartPictureGeometry.LegPath`), a TO-220 with each leg named - **a transistor's letters explained under it, "E = Emitter",
  "C = Collector", "B = Base"** (owner request, 2026-11-09; G, D, S for a field-effect one - `PartPicture.LegendOf`, only when every named
  lead is one of a set's letters), **a 78xx regulator by ROLE - INPUT, GROUND, OUTPUT from left to right, as every maker's stands, "IN = Input",
  "GND = Ground", "OUT = Output, +12 V" under it - numbered AS THE BOARD NUMBERS IT** (owner question, 2026-11-09: "is it always implied that
  1=Input, 2=Ground, 3=Output?"; `PartPicture.RegulatorOf`): the C128 310378's U59 is 1, 2, 3, but the C64 250407's and KU-14194HB's KiCad
  footprint numbers VR1 and VR2 1 = input, 2 = output, 3 = ground (the middle leg and the tab) - measured from the pads' places - so the pins'
  names say which is which, else the board's KiCad nets (ground's by name, the output's naming the voltage; `PartPicture.Of(..., nets)` - the
  popup's `_pinNets`, the pane's KiCad pins, drawn again as they arrive), else the datasheet's 1, 2, 3; what does not settle it draws nothing
  - crystals, ferrite beads and coils, EMI filters, resistor packs and pin headers. **A part lying across
  has leads only as long as their labels need** (owner request, 2026-11-09: "there is no reason to have such long legs, as it does take
  space from the right-side table/info" - `PartPictureGeometry.AxialLeadOut`; 250 wide whatever the body until then) -
  each lead with its pin number and name, clickable as the chip drawing's pins are. **The shape comes from the PACKAGE** (a capacitor
  with none only when its friendly name says the shape), **electrolytic from the friendly name and the value, never the description**,
  **polarity from the pins' names, else KiCad's convention** (a polarised capacitor's pin 1 is +, a diode's pin 1 the cathode -
  checked against the boards' KiCad nets, and again 2026-11-09 on the C128 310378: KiCad's DO-35/DO-41 footprints make pad 1 the square
  one, the cathode's, and every diode there to ground has pad 2 on it); a doubt, a contradiction or a pin with no lead draws nothing - a trimmer too (Open128's C20,
  "Trimmer" 4pF-40pF, is no disc). Measured on the converted boards: 750 of 2,906 components drawn; the rest have no package - setting one
  draws them.
  **A logic chip CRT knows is drawn WITH ITS INSIDES, in the case's place** (owner request, 2026-11-16: "visualize its internals for e.g. its
  logic cirquits ... the very simple chips like AND, OR, XOR, NAND etc."; "OK, do it" to: the gates and the 157/257 family first, always in place
  of the plain case, each pin colored by its expected reading): **the case is the plain case's, the theme's `Card_Bg` and `Fg`** (owner
  request, the same day: "it should have the same color as the normal drawn pinout IC" - a black, then a charcoal case went), the gates outlined
  in `Fg` as the datasheets draw them, **each pin a square in the color of its DIRECTION** (owner request, 2026-11-17: "instead of coloring the
  pins depending on its expected oscilloscope reading, then I would like to color it for its pin direction, as seen in the pinout ... Not
  connected + Power + Other + Unknown can all have the same lightgrey'ish color ... the Input/output one needs a new color" - by the expected
  reading until then): green an input, red an output, blue an input/output (owner request, the same day: "change the "Input" color to a nice
  green'ish color, and then have the "Input/output" as the blue'ish color" - blue, red and purple until then), grey anything else
  (`PinDirectionKinds`) - **exactly the direction the pin list gives it, "Unknown" grey**, the datasheet's (`LogicChip.DirectionOf`) only for a
  pin the list gives none, as its name is (`PinDirectionKinds.ByPin`). **THE DATA SAYS IT, NOT THE DRAWING** (owner request, the same day: "I
  would rather then convert the data, so it also will show correctly in the text part of it ... make sure it also gets done when we go-live"):
  the conversion gives every pin of these chips its datasheet's direction, and of other ICs too (`DatasheetPins`, `ConversionPinouts` below) -
  three of four listed pins said "Unknown". **AND EVERY OTHER DIP IS THE SAME CASE, EMPTY** (owner request, the same day: "unify ALL pinout IC's so they look the same,
  meaning that IC's where it has no data (like e.g. the CPU or VIC-II etc) will look like the new ones ... so we can get the same directions
  applied to it"; `LogicChipGeometry.EmptyCaseFor`): its pins colored the same way, its body a real one's proportion - three pitches (300 mil),
  six (600 mil) for a package named "wide" or of 24 pins or more; only a single row (SIP, TO-92, TO-220) keeps `PinoutGeometry`'s plain case.
  **A SURFACE-MOUNTED CHIP TOO, AND A SQUARE ONE WITH PINS ON FOUR SIDES** (owner requests, 2026-11-18: "Drawing square packages ... there
  might come new hardware soon - e.g. Amiga 500 or Amiga 1000", "It has a lot of SMD components"; every case CRT.Data's
  `ComponentVocabulary.ChipCaseOf`, THE ONE RULE): a SOIC, SO, SOP, SSOP, TSSOP, TSOP or SOJ is numbered as a DIP and drawn in its case, and
  a chip's datasheet fits it (`ChipNames.PackageFits` compares the case, layout and count - a 74HC08 in a SOIC-14 is drawn with its gates);
  a PLCC (an ODD number of pins a side - the rectangular PLCC-32 is none) or a QFP (LQFP, TQFP, PQFP; the plain name only - "QFP-100
  14x20mm" is rectangular, none) is the square case of `QuadCaseGeometry`: the pins counter-clockwise from pin 1 - a QFP's at the top of the
  left side, a PLCC's in the MIDDLE of the top - the top left corner cut, the dot by pin 1, the names over and under the case written upright
  reading from the bottom up (`PinoutDrawing.RenderPins`), three-digit numbers on wider squares, the legend under everything
  (`PinoutLayout.IsQuad`, `PinSide.Top`). The KiCad import names them from KiCad's footprint names ("SOIC-14_...", "PLCC-84_...", a square
  "LQFP-64_10x10mm_...") when the pads agree. No SOT-23, QFN, BGA or SMD passive is drawn yet - **and the A500 and A1000 have no
  surface-mounted part at all** (investigated 2026-11-18: every A500 revision to the 8A and the A1000 are through-hole; the Fat Agnus is a
  PLCC-84 in a socket; the A600 and A1200 are the SMD ones). **A CRYSTAL OSCILLATOR'S METAL CAN** (owner request, 2026-11-18: "investigate
  what kind of components an Amiga 500 and Amiga 1000 have, and then support those" - the A500's X1, the A1000's OSC1;
  `ComponentVocabulary.OscillatorOf`): "Oscillator DIP-14" with pins 1, 7, 8, 14, "Oscillator DIP-8" with 1, 4, 5, 8 - no chip's case, so no
  count and no "Add the N pins" - drawn as that DIP's places with only those four (`LogicChipGeometry.CanFor`, `PinoutLayout.IsCan`), its
  body a real can's proportion, round but at pin 1's square corner, its rim pressed round the top; `pin.outside_package` refuses a pin of
  no corner, naming the four. The KiCad import reads KiCad's "Oscillator_DIP-14" on exactly those pads - the Open128's 16 MHz Y1, so the
  conversion gives it on both C128 boards (`DataTreeConversionShippedDataTests`). The legend names the directions of the pins DRAWN alone.
  **All of it discreet** ("I do think this is 'too much color'"): per direction and theme a muted
  ink for its square's edge, a pale (dark, on the dark theme) tint for the square and a number on it, and its wires' own color
  (`PinoutChip_<Kind>`, `_Bg`, `_Fg`, `_Wire`; `PinDirectionColors`; in `ThemeContrastTests`) - **the color only in the squares and badges: every
  number near-black (white on the dark theme) and every wire one quiet grey** (the owner's pick of seven variations drawn from the 250407's U8 and
  U27: "A for the pin-background colors + D for the pin text color + E for the grey wires"), and under it a legend, "Pin direction:", of those drawn, one a line in a column beside it (owner request, 2026-11-17) -
  **not what the chip is** ("the name is already given elsewhere (e.g. in header line)"; the catalogue keeps no description since). The pin
  lit has no ring round its square, only the strip behind it; the numbers are not bold (owner requests, the same day). **NOTHING IS WRITTEN AT THE PINS INSIDE THE CASE** ("I do not think
  this text inside the IC is needed (e.g. "GND" and "VCC") as there will always be a text for the pin itself"): no stub and no name at the supply
  or a pin not connected, and every pin named OUTSIDE - the board's name, else the datasheet's (`PinoutDrawing.Show`). **AND THE REST OF THE
  BOARDS' LOGIC CHIPS THE SAME DAY** (owner request: "OK, now go ahead and make the rest"), each family laid out its own way (`LogicChip.Layout`,
  a part of `LogicChipGeometry` each): the 125/126's buffers with their enable from the pin above; the 153's 4-to-1 selectors (a multiplexer's
  select or enable comes from its pin when that is just above it on its side - since then the 257's first takes S and its last G by wire);
  the 4066's switches (contacts, an open blade, a dashed link from the control's wire); the 7474 as a flip-flop symbol (D and the clock's
  wedge on its back, R and S from the pins above and below, Q-bar and Q turning back to their pins); the 175, 273 and 373 as the datasheets'
  arrays - a column per side, an element per flip-flop or latch, and a COMMON CONTROL SECTION at each column's ends with the shared clock,
  clear or enable, joined across to the other column's; the decoders and the 193 as blocks, every terminal at its pin, a weighted input
  written by its BIT ("A0", "D3" - its weight "1", "2" read as more outputs beside a decoder's "0" to "3"); the 240/244 and 245 down the
  middle, each halfway between its two pins' rows (the 244's group enables by badge, the 245's DIR and enable through a section on top); and
  the 555/556 as their functional diagrams - two comparators (THRES against CONT, TRIG against "1/3" written outside its back), the flip-flop,
  the output stage and the inverted open-collector discharge, the wires between them inside the timer (pin 0, never lit). Not drawn: the
  74629, 74123 and 4044 (oscillators, monostables, and a pin-out not checked against a datasheet). **THE INSIDES KEEP ROOM FROM THE CASE**
  (owner request, the same day: "a little vertical/empty spacing between the top/bottom gate borders and the frame of the IC ... I want to stand
  out for these pinout IC's, so I will appreciate some extra good quality in these"): a symbol `FrameClear` (8) from every edge, a badge
  `BadgeFrameClear` (6), nothing near the notch or pin 1's dot (`NotchRadius`, `FirstPinDot`, `DotRadius` - the painter's own numbers) - a
  column's control section is over its control's row, as an element is over its own, and a layout short of room asks the case for more end
  padding (`Case(..., endPadding)` - the 556's). `LogicChipGeometryTests` holds every chip to it, judging a gate by its outline - a timer's
  comparator and output stage are triangles that nest - 4 pixels from any other symbol. **AND EVERY MARK INSIDE A GATE KEEPS CLEAR OF ITS OUTLINE**
  (owner request, 2026-11-17: "the +/- is too close to its borders ... this "1/3" text could have same text size as the other texts inside this
  IC ... we need a high quality with a lot of details. There could be others with same issue"; `LogicChipGeometry.Marks.cs`): a comparator's
  "+" and "-" are strokes, a multiplexer's numbers, a stage or Schmitt mark each in an area `MarksOf` places `MarkClear` from the outline's ink
  (the strokes' widths counted), and a gate is as large as its marks need - a comparator by `ComparatorHalfHeight`, a multiplexer by
  `MuxHeightFor`, a buffer 30 by `BufferHeight` with its mark as large as fits, down to half; the 240's and 244's buffers, too small for any, are
  drawn without it (`LogicChipGeometryTests` lists them, so another is a decision). A timer's "1/3" is plain ASCII at the marks' size, in an
  area of its own (`TagArea`) on a stub of wire. Pure parts: the catalogue
  `LogicChips` (CRT.Data since 2026-11-17 - the server's conversion asks it for directions), the placing `LogicChipGeometry` (and its `.Blocks`, `.Arrays`, `.Switches`, `.Timers`, `.Marks` parts), the colors
  `PinDirectionColors`; painted by `PinoutDrawing.Inside.cs` and `.Symbols.cs`, so the popup and the "Pinout" page light and pick its pins as on
  any case (the layout's `Pitch` is 24 there - `AreaOf` goes by it). **The catalogue is typed from the datasheets in the MiniPro models' own
  pin-out strings, and `LogicChipsTests` holds every chip with a model (`LogicIcReferenceModels`) against it** - a combinational chip for EVERY
  input combination, the 4066's switches both ways, a sequential one (7474, 373, 193, 556) through thousands of pin changes, by the TEST's own
  reading of what each terminal role does (a unit's behaviour is in no app code: it would be code only tests call) - a gate chip with no
  model must have a modelled one's pin-out, and the 175, 273, 245 and 555 are spelt out pin by pin (the test lists them, so one added without a
  model is a decision). **The drawing's connections are read back off it** (`LogicChipGeometryTests`, over every symbol: wire ends on pins,
  terminals and badges, a symbol passing a pin's net between its own terminals of it; every unit's every pin reached through the symbols
  standing for it; no wire crossing another or a symbol, no badge on a wire or a symbol) - so what no wire can reach (the 7410's 1C, the
  74133's H-M, a multiplexer's shared select and enable from elsewhere, the 153's select from the other side, each 244 buffer's group enable) is
  a stub ending on a BADGE with the pin's number in its color (`LogicPinBadge`), never a crossing wire. **A component is matched by its number** (technical name, then part number; any maker's prefix, family and suffix; the first word)
  **and drawn only when nothing the board says contradicts the datasheet** (`LogicChips.For`: a category no chip has, a package of another pin
  count or kind, a pin past the case, a ground or supply NAMED elsewhere - whole names only, `ChipNames`, so "CE - GND" is no ground; a
  direction TYPED is no judgement, as KiCad types inputs strapped to a rail "Power" or "Ground" - code review, 2026-11-17, measured on the
  shipped boards; `IcPinouts.For` the same) - with no package too, and with no pins listed (the popup shows its pinout
  section for it). Measured 2026-11-16 on the 14 converted boards: 198 components drawn (107 before the rest), none turned down.
  **The board's own lists open in the pane too** (slice 4a, 2026-10-26; `ComponentPane.Board.cs`,
  `TabDrafts.OpenBoardPartAsync`): the left column's "Files", "Links", "Credits" and "Important
  signals" show one of them in place of a component (`PaneBoardPart`) - Schematic images too since
  slice 4b; KiCad data opens a panel of its own there (below). Each list is ONE step when changed
  (`BoardPartEdits`, replaced as a whole); **a list is shown and written in the board's OWN order** -
  grouped by category until 2026-10-30 - so the board's list as the pane shows it is the SAME board,
  and opening and leaving a part changes nothing. **A file, a link or an important signal (a credit
  until 2026-11-14 - the credits are kept in date order since, below)
  MOVES up or down past ANY row, whatever its category** (owner requests, 2026-10-29 and 2026-10-30:
  "the entire line moving up/down, and not only within its own category ... I also want to be able to
  rearrange the categories") - **DRAGGED by its handle**, Font Awesome's up-down (U+F338) at the row's
  right edge under the HAND cursor (the north/south one until 2026-11-01 - owner request: make it clear
  it can be grabbed), the row a dashed placeholder while it moves (owner request,
  2026-10-30: "instead of having the up/down arrows, then please have a 'North/South' icon and then drag
  the whole line up/down, just alike in the workbook for photos. It should show a placeholder when
  dragging"; `ListRowDrag`, the Maintainer tab's own; the Schematic images' cards keep Move up/Move down
  - "those panels are much larger"), or **Alt+Up / Alt+Down in its boxes** (`OnRowKeyDown`, the
  focus kept in the same box - never on a drop-down list, where those keys open it; `BoardPartEdits.CanMove`/`Moved`, `ComponentPane.MoveRow`). A drop or a
  move is the list's ONE step; the rows are replaced only after `ResetRowDrags`. **A FIELD A ROW NEEDS
  IS AN ERROR, MARKED ON ITS BOX** (owner requests, 2026-10-30: "'What' and 'Name or handle' must be set
  ... In 'Links' then all 3 fields must be filled ... Same for 'Files' ... the 'Important signal name'
  must not be empty"; and 2026-11-01: "highlight the problematic cell with a helper what is missing ...
  These errors must be flagged in 'Board status' and then it should not be possible to submit the draft
  board"): a file and a link all three, a credit "What" and "Name or handle", a signal its net and its
  name - **CRT.Data's `BoardRowRequired`, the ONE rule**: `BoardDataChecks` makes each empty one the
  error `row.required_empty` on its cell in BOTH scopes (the table, the draft's row, `StopForErrorsAsync`
  - and the server refuses it; a submission's credits and important signals are checked since, server
  5.0.0); Board status lists each list with such rows (`BoardGapKind.Incomplete*`, its button opening the
  list), the errors row counting the others. **The pane puts the row into the draft AS IT IS** and frames
  the empty box red with "Required before submitting" under it (`...Missing` on the row, the `Missing` and
  `Required` styles); a row with nothing typed in it is no row - the category "Add link" offers from the row above is no
  typing (`ComponentPaneBoardLinkRow.OfferedCategory`; code review, 2026-11-01). Until 2026-11-01 the pane held such a row
  back with a line under it - so nothing but the pane knew - and the table DROPPED an important signal
  missing a half on save (a warning, "left out when saving"); **no mapper drops a row now**
  (`BoardWorkbookSchemaTests`). `BoardPartRequired` only makes a new file's row (it named the fields by the pane's headings
  too, `EmptyOf`, which nothing but its tests ever called - deleted 2026-11-15). "Add
  file" fills every field - the last row's category, else "Resources" (`BoardPartRequired.NewFile`).
  **A LINK'S ADDRESS SUBMIT WOULD REFUSE IS MARKED THE SAME WAY** (code review, 2026-11-01:
  `BoardDataChecks.IsRefusedLink`, the rule of the error `link.not_web`, on a board's links and a
  component's, the helper `ComponentPaneWording.LinkNotWeb`) - "Open link" opens "www.lemon64.com", as
  `LinkTarget` adds the scheme, and nothing on the row said Submit would not take it.
  **ORDER IS A CHANGE** (owner decision,
  2026-10-30: "a change of (any) order should also be submitted as a change" - `BoardRowOrder`, below):
  **a board part's "Draft" mark is the differ's answer for that section OR its order**
  (`ComponentPane.ListDiffers`). **"Open file" on a file and "Open link" on a link** (owner requests,
  2026-10-29, and 2026-10-30 for the labels - "Open" until then): a file found as every file of the draft is (`ComponentPane.OpenFileOfBoard` - the "Scope
  measurements" notes' path too), a link by `LinkTarget`'s rule (the PDF export's - a scheme added when
  typed without one; mailto: as it stands, any other "scheme://" no link), both through `ExternalTargetLauncher`. **The part's ONE headline is the pane's
  title with its count** ("Files (3)", `ComponentPaneWording.PartTitle`; owner request, 2026-10-29: two
  headlines for the same thing) - a row not in the draft yet not counted (its `Committed` null). A board file added goes to "Board local files/" under a free name and
  is saved at once, as a component's. **An important signal's KiCad net is SHOWN AS TEXT, first, and
  never typed** (owner request, 2026-10-29: "they should not be editable ... switch the columns"): a new
  signal PICKS its net under the list from the board's nets no row has
  (`ImportantSignalSuggestions.NetsToAdd`; "Add signal" on only for one of them), and comes named as it
  would be suggested (`StartingNameOf`) - the name is the row's box. The nets are read on the pool
  (`TabDrafts.ReadNetChoicesAsync` - the files the Schematics tab draws, `KiCadProjectLoader`) and
  handed over once read (`UseNetChoices`); without KiCad data there is nothing to pick; a row naming a
  net the panel will not find (from the table, or older data) says so under it
  (`KiCadNetChoices.Finds` - `KiCadNetNames`' one rule). A heading row's button column shares its
  width with the rows' (`SharedSizeGroup`, in a `Grid.IsSharedSizeScope` panel) - an empty Auto column
  in the heading widened its star columns, and the labels stood off their boxes.
  **Pictures and their colours** (slice 4b, 2026-10-26; `ComponentPane.BoardPictures.cs`, the left
  column's "Schematic images"): a card per picture - a bordered panel of its own, its name box under
  "Schematic name" - with a preview of the picture and the components marked on it (`PicturePreview`,
  every position `PicturePreviewGeometry`), drawn in the colours as they are picked - a colour picker
  and opacity slider for "Schematic image" ("Selected components" until 2026-10-30) and "Thumbnail",
  and **a colour picker and opacity slider for "Traces on this side" and for "Traces on the other side"**
  (owner request, 2026-10-30 - before, this side's copper took the highlight colour and both sides its
  opacity + a quarter; that is still what a blank column draws) - and "Use for all schematic images".
  **The traces' colours are ONE rule, `TraceColours.Resolve`** (CRT.App's `Handlers/Geometry`), which the
  Schematics tab's copper (`TabSchematics.KiCad.Render.cs`) and the cards' previews both draw by - a schematic
  sheet with its own blank, `TraceColours.SheetBlankHighlight`, on its card too once the views say it is one; their
  columns are the board file's `traceHighlightColor`, `traceHighlightOpacity`,
  `oppositeTraceHighlightOpacity` (`BoardSchematicEntry`, written only when filled - server 5.0.0). **An opacity given
  holds for every trace, the one under the pointer too, and on a schematic sheet** (owner report, 2026-11-03: "even if I change
  the opacity down to 5% ... it uses a solid/100% opacity" - a hovered net was always 1.0, and a sheet went by the highlight's
  columns alone); it stands out under the pointer only while blank (`TraceColours.ThisSideStroke`/`OtherSideStroke`/`...ZoneFill`),
  as published boards keep. **A new board's image starts with Thumbnail at 80% and its traces in the Schematic image's color**
  (owner request, 2026-11-03; `PictureColours.ForNewBoard`, only with no published board: the highlight's color is written, so a
  blank trace color follows it - blank, it is DeepSkyBlue beside an IndianRed rectangle). **The previews stand on the card's RIGHT**
  (owner request, 2026-11-03; `ContributeWidths.PreviewDragged`: their handle dragged left widens them), **"Use colors for all
  schematic images" stands right under "Mark components manually"** (owner request, 2026-11-03), and **a color picker's list has a dropper** (below). **The previews** (owner's pick, 2026-10-29;
  `ComponentPane.PicturePreviews.cs`): the big one ZOOMS - Ctrl+scroll at the pointer (the wheel alone
  scrolls the cards), drag to move, double-click whole - and, ZOOMED only, asks for the picture decoded
  sharper (`SharperWanted`, `PicturePreviewGeometry.SharpWidth` steps, ONE card's sharp image held at a
  time - asked on every resize, widening the previews decoded every card; one decode per card at a
  time, the widest asked meanwhile next, a decode never shown disposed; asked again at the next zoom, or
  once the pointer RESTS on it (`PicturePreview.PointerRest` - asked as it passed, two zoomed cards took
  the one sharp image from each other), once another card took it). Shown whole, the pictures are read
  for the previews' width in `PicturePreviewGeometry.WholeWidth` steps - again only when a drag of the
  width ENDS past one, only while the pictures part is open, never for a card already being read as
  wide (`WantsPreviewFor`); never wider than the picture itself (`NoWiderThanThePicture`, the sharp
  reads' cap too); one read held per picture (the narrower let go of, `PaneImageCache.Forget`), and **a
  wider one held serves narrower previews with no read** (`TryGetWiderRead`; code review, 2026-11-01:
  every card made again decoded from disk once they were dragged narrow); a wider read that fails
  blanks nothing and may be asked again. Under it a thumbnail-sized
  one in the Thumbnail colours; "Traces preview" ("Traces on the preview" until 2026-10-30) has two
  ticks, "This side" and "Other side" (owner request, 2026-10-29: "so we can have both in preview") -
  this side's copper in its colour (blank: the Schematic image colour, its blank DeepSkyBlue, the tab's
  for copper - not IndianRed, the rectangles'), drawn OVER the other side's, the tab's order, each side
  at its own opacity (`PicturePreview.ThisSideTraceOpacity`/`OtherSideTraceOpacity`); both sides read ONCE
  (`TabDrafts.PreviewTracesAsync` - "Mark all automatically"'s plan, `KiCadPreviewTraces` placing them as
  the tab places copper; the cards asking at once share ONE read of the KiCad project,
  `ReadKiCadForPreviewsAsync`), the ticks kept by name AND file while the part is open - never put back
  on an image that can no longer show traces - a read answers only while it is the latest for its card
  (`TracesAsk`), and another KiCad view picked lets go of what was read, ticked or not (`ForgetTraces`).
  **An image with no KiCad data
  SHOWS NO KiCad controls** (owner requests, 2026-10-29 and 2026-10-30: "less disabled elements to
  relate to"): the traces' colors and opacities, "Traces preview", "Align KiCad" and "Mark all
  automatically from KiCad" are HIDDEN unless the board has KiCad files and the image a view picked
  (`HasKiCadData`); shown, the ticks and Mark all are greyed out until KiCad is aligned
  (`CanShowTraces`, `CanMarkAutomatically`), the reason in their tooltips. **A picture with a KiCad view, a side of the board
  or a schematic sheet, not aligned yet, says what comes next** in the amber
  notice under its KiCad view (owner report, 2026-11-01: "it is not clear that I must first do the
  'Align KiCad', before I can do the 'Mark all automatically from KiCad'"; `AlignsFirst`,
  `PictureToolWording.AlignFirst`). Which views are sides of the board the pane is handed with the views
  (`UseKiCadViews(..., boardSides)`, `BoardKiCadFacts.BoardViewsOf`), for a blank trace color alone (Orange on a sheet); null
  while not known. Highlights are
  drawn with the Schematics tab's edge rule (`SchematicHighlightsOverlay`: the edge 1.4 x the fill).
  The previews' width is dragged at any card's handle, the same on every card, kept per board as the
  left column's is (`ContributeWidths`) - **and never takes the settings beside them below
  `ContributeWidths.SettingsMinWidth`** (owner report, 2026-10-30: dragged to 0px): a drag stops there,
  and narrower cards show the previews narrower, the width chosen kept (`PreviewShown`,
  `ComponentPane.UseCardsWidth` from the cards' SizeChanged). **Under the thumbnail, once a picture shows a KiCad view, how many components that view
  shows and how many are marked on it** (owner request, 2026-11-01; `KiCadComponentTable.CountsByView` - a side by
  marking's own `IsOnSide`, a sheet by its parts - handed over with the views, `UseKiCadViews`; the marks of the
  region shown), in the default text color, not a hint's grey (owner request: "must be more visible"). **Told apart
  once any is by hand** (owner request: "If any components have been manually marked, then I think it should show
  like this"): **a mark is KiCad's while it lies exactly where its footprint or a unit of its symbol puts it under the picture's alignment**
  (`KiCadFootprintMarks.CountAutomatic`, `ViewFootprints`) - told from the rectangle, so NO board file changes; one
  moved by hand, or on a picture not aligned, is manual. **The card's
  buttons** (owner request, 2026-11-01: "the user most likely will NOT manually mark components when KiCad data is
  available"): "Align KiCad data" ("Align KiCad" until then) and "Mark all components automatically from KiCad" beside
  it, then "Mark components manually" ("Mark components") on a row of its own; "Delete schematic image" and "Use colors
  for all schematic images". **The Schematic images part takes the
  pane's whole width**; every other part and the component keep `ComponentPane.ReadableWidth` (980) -
  under that cap a wide preview was what squeezed the settings. ONE step for every picture's
  colours (`BoardPartEdits.WithPictureColours`, by name AND image file); written as the board keeps
  them, a colour by NAME when it has one (`RectGeometry.ColorText`), an opacity as "30%"
  (`PictureColours.OpacityText`). **A picker writing back the colour it shows writes nothing** (the
  row's setters compare with what is shown - a blank colour shows CRT's default, and the picker would
  otherwise write it). Adding, naming, matching, ordering and removing pictures are the cards' too
  since step 3 (below, "The pictures ... ON THEIR CARDS"). `BoardSchematicEntry.ReadColours`
  is a METHOD: the row's properties are its columns, counted by reflection. **The part marks the
  components of the region CRT shows** (`ShowBoardPart(..., region)`). **The pane reads each picture
  ONCE** - its thumbnails and the previews alike (`PaneImageCache`; code review, 2026-10-26): kept by
  WHERE THE BYTES LIE, their length and write time - never by name, which another board's file or bytes
  put back share - and a load from before the cache was let go keeps nothing (`Generation`). **A
  picture's own size comes from its header for every type CRT shows** (`ImagePixelSize`: PNG, JPEG,
  GIF, BMP, WebP - `FromBytes` for bytes in memory, the scope's screen picture; the ONE reader of picture
  headers, never a copy beside it); with it unknown, the preview draws no marks rather than wrong ones.
  **Contributor mode is GONE** (slice 6, 2026-10-26 - the plan: "Mark components and Align KiCad open
  the Schematics tab in that tool, with a bar and a Done button."). **Each picture card has "Mark components" and "Align KiCad"**
  (the latter only on a board whose draft lists "KiCad data/" files, for a picture with a CAD name):
  what the pane holds is saved, then `Main.StartPictureTool` opens the Schematics tab - on the board
  read again first when the pane's saves left it behind (`Main.OnBoardShownUpToDate`, the one
  after-load hook "Show on board" uses too, `DoWhatWasAskedAfterLoad`). **The tool WAITS for what it
  works on** (`TabSchematics.PictureTools.cs`; `PictureToolStart` decides): the picture's image read
  (`ImageSettled`, end of the selection change), and for aligning the board's KiCad data settled
  (`KiCadSettled` - at the end of the KiCad load, and from Main for a board with no KiCad files, which
  asks for no load); what can never come is REFUSED with the reason on the bar, never waited for. The
  bar FOLLOWS the label editor and the calibration (`FollowPictureTool`, called wherever either starts
  or ends): Done is their own save, Cancel their own cancel; a tool someone asked for reports its end
  (`PictureToolEnded`) and Main goes back to the Contribute tab; a board load forgets it silently.
  **The label editor's Done follows the bar BEFORE it reads the board again** (code review,
  2026-10-26: the reload's reset forgot who asked, and Done never went back). **A board read again
  WAITS while a tool is on** (`Main.WaitsForTool`, run when the tool goes off - `ToolOff`): the
  reload reset the tab and threw the label editor's unsaved rectangles away; a tool asked for while
  one is on shows the one that is on. **And ANOTHER board asked for while a tool is on shows the tool
  instead** (`Main.RefusesAnotherBoardForTool` - a workbook or device of another board, "My drafts", a
  board just made; code review, 2026-12-07: the drop-downs, greyed out, were set from code and the load
  dropped the rectangles) - a new way to switch boards asks it first, BEFORE it changes anything (a workbook card of
  another board kept the device pick it wrote; "Add a new board" is refused before its dialog opens - code review,
  2026-12-07). **The drop-downs filled again - a data check's new main file, a board hidden or shown on the
  "Configuration" tab - wait for the tool too** (`thisSelectionsRefreshWhenToolEnds`, run by `ReloadWhatWaitedForTool`),
  **and "Align KiCad" locks the thumbnails and the drop-downs as "Mark components" does** (`UpdatePictureToolNavigationLock`;
  a picture asked for by name - the "Workbooks" tab - is dropped while either is on, `SelectSchematicByName`; code review,
  2026-12-07: the alignment was saved as another picture's). Each session of the label editor
  starts with no undo (`BeginLabelEditorMode`). **What waits for a board load belongs to the load that TOOK
  it** (`Main.TakeWhatWaitsForLoad`): one that never reached its end leaves nothing for a later
  reload to run out of the blue.
  **A right-click on a component turns its highlight on or off, and that is all** (owner request, 2026-11-05: "I
  do not want that, and I want its old behaviour" - a menu from CRT 4.0 until then). **"Edit component" is a button
  on its popup, for everyone** (`Main.EditComponentFromPopup` -> `EditComponentAsync` -> the pane, its draft made by
  `OnCurrentDraftAsync`): the popup goes, as it stands over CRT's window, and with a picture tool on that tool is
  shown instead. Not on the Contribute tab's own preview of the popup, nor on a popup still open once another board
  is shown (`ComponentInfoWindow.OfferEdit`, `FollowBoardShown`), **and it opens on "Basics"** (owner request,
  2026-11-07; `TabDrafts.EditComponentAsync`). **The log ALWAYS holds its debug lines** (owner request, 2026-11-07:
  "remove this checkbox and then always write this detailed logfile" - "Write a detailed log", contributor mode's
  heir, went; `Logger` has no switch). **What it also did, every board's data checked at launch into the log, went with it**
  (owner decision, 2026-11-07: its findings "should show just like any other error or warning in the "Contribute" tab"):
  `DataValidator` is gone, and **a published board with no draft shows its OWN errors and warnings** there, badges, list
  rows and "Overview" panels as a draft's (`DraftStatusReader.PublishedProblemsCached` - the very checks, on the published
  file, read off the UI thread for the board SHOWN, one published board's read kept at a time; `TabDrafts.ReadPublishedProblemsAsync`),
  **only once the tab is shown** (code review, 2026-11-08: every board shown on another tab was checked whole, for badges
  nothing else shows), the board status's panels waiting for that very check (`PublishedProblemsOf`).
  The STORED `contributorMode`, `validateDataOnLaunch` and `debugLogging` stay written as found: CRT 3.x reads the same
  settings file and goes by them.
  **"Clone component from another board"** (owner request, 2026-11-04: "select a hardware, a board and then a component ... clone all its data
  to this component. It will not change the component name, but all other data should be identical"; `ComponentPane.Copy.cs`, every rule CRT.Data's
  `ComponentClone`; "Copy from another board" until then, by part number with parts to tick): a panel over the page picks the hardware
  (the board shown's first), the board - any OTHER published board, read when picked (`TabDrafts.ReadCloneSourceAsync`, under the BusyOverlay; never
  a draft of it) - and the component, and says what that one is (`ComponentPaneWording.CloneFacts`). **Once used it opens on that hardware and board, the component
  empty** (owner request, 2026-11-04; `thisCloneRemembered`, for the run: one board's chips go across one after another). "Clone" is ONE step: every field, category and
  package included, pins, replacement parts, pictures, baselines, files and links, what the component held of those gone. **Its label and where it is
  marked stay** - a rectangle is a place on THIS board's pictures. **A file comes with its bytes** under a name no file here has, or an undo can bring back
  (`NamesHere`; the same bytes under its name, or another name in the same folder, are there already, so cloning again is no step), and **a row citing one that did not come is left out and said**.
  **Regions as far as this component has room** (`ReadingOf`): in every region on both, its rows as they are; of one region there, for every
  region here (the component must not vanish from the other); of one region here, what that region shows there, in it; on a board with no regions nothing
  says a region - a row that did would switch its PAL/NTSC buttons on.
  **"Also on other boards" IS GONE** (owner request, 2026-11-11: "for now we should remove the button 'Also on other
  boards' and its functionality, as I am not sure I want it done like this"): the component's button and the board files'
  one, their panels, `ComponentCopy`, `ChangedFiles` and `AlsoOnOtherBoardsOutcome` - all in git history (before
  2026-11-11) should it come back in another form. A change to the same part on another board is made in that board's draft.
  **"Fill pins from KiCad" ("Fill from KiCad" until 2026-11-03) and "net on this board"** (2026-10-26 - the plan: "On a KiCad board, Fill from
  KiCad adds each pin's net and its name from the symbol. The popup shows the signal name and 'net on
  this board' side by side"; `KiCadComponentPins`, read from the loaded data by `KiCadPinTable`): the
  FIRST PCB file's pads give the pin numbers and nets (`KiCadReferenceMatcher`'s rule), the schematic's
  symbol pins - every unit, from the sheet's own `lib_symbols` (`KiCadSchematicSymbol.Pins`) - name a pin
  before the pad's own `pinfunction`/`pintype` (KiCad 6+; all a board without a schematic has). Names
  in CRT's spelling ("~{RESET}" is "/RESET" - **an active-low pin is written with "/" before it, everywhere** (owner decision,
  2026-11-17: "use "/" everywhere" - as 11 published boards write 687 names, "~RESET" until then; `KiCadNetNames.Readable`, a
  logic chip's datasheet names by `LogicChip.NameOf`, the pane's hints; a net's name as an important signal stores it is the
  loader's, untouched), "R/~{W}" "R//W", "~" none; a pad number EVERY pad's name ends in is taken
  off - a real name may hold "_"), directions in `ComponentVocabulary`'s words, a supply pin told by its
  NAME too (the live 250469's library types every pin "input"). **The net is never stored** - it is the
  board's, read when shown: beside each pin in the pane (the host reads the pins whenever a component
  is shown - `ComponentPane.ComponentShown`, `TabDrafts.LoadKiCadPinsAsync`) and in the popup
  (`TabSchematics.KiCadPinNetsOf`, the KiCad data loaded for the board on screen). "Fill from KiCad"
  adds the pins missing and fills in EMPTY names and directions only - never what was typed - as ONE
  step, a direction the datasheet's where CRT holds one (`DatasheetPins`). **"Fill pins from datasheet"** (owner request, 2026-11-17)
  does the same from the datasheet CRT holds of the chip (`DatasheetPins.PinoutOf` - `LogicChips` and `IcPinouts`, names and
  directions, by the very `KiCadComponentPins.Fill`), offered while it would add or fill in something, and then IN PLACE OF "Add the N
  pins of DIP-40", which adds bare pins. The pins are asked for again when the draft's KiCad files change while the component is shown
  (`ComponentPane.FollowKiCadFiles`, after every change and save), and a read answers only the ask it
  was started for (`KiCadPinsAsk` - an older read ending last never wins); an older file's pad on
  KiCad's "no net", (net 0 ""), is on no net (the loader marks it `IsNoNet` - its name reads "0").
  KiCad's escapes in a name ("~{RESET}", "{slash}", "~") are read by ONE rule,
  `KiCadNetNames.Readable` - the pins, the nets shown and the signal suggestions alike. The board's
  KiCad project is read for the pane by ONE helper (`TabDrafts.ReadBoardKiCadAsync`), and "Show on
  board", lighting a net and the picture tools hand the board on screen over by one
  (`SaveAndHandOverBoardOnScreenAsync`).
  **Important signals: suggestions and click-to-light-up** (2026-10-26 - the plan: "pick nets from a
  searchable KiCad list, with suggestions and click-to-light-up"; `ImportantSignalSuggestions`,
  `ComponentPane.SignalSuggestions.cs`): once the nets are read, every net whose WHOLE name says what it
  is - a supply, ground, a clock, a control line, a bus line - is suggested under the name the live
  boards use ("+5VDC", "9VAC", "Ground", "Clock; PHI2", "RESET", "A0"); a net a row has is never
  offered (`KiCadNetChoices.NormalizedOf` - the panel's rule). **A suggestion's name is a BOX**, changed
  before it is added (owner request, 2026-10-30: "show the suggested names in an input text field") -
  added under what it holds, the suggested name when it is emptied (`ComponentPaneSignalSuggestion
  .NameToAdd`). "Add" and "Add all suggestions" are one step each, taken after what the boxes hold is in
  (a net just typed is not added twice). **The list is changed in place** (`InPlaceList.Sync`, a
  suggestion kept by its net and suggested name - `IsTheSameSuggestion` - so a name typed survives):
  every box left commits the signals, and a list rebuilt then threw away the "Add" a press had gone down
  on. "Show on board" is off on a board without KiCad
  data - there is nothing to light. "Show on board" on a row or a suggestion is `Main.ShowNetOnBoard` ->
  `TabSchematics.ShowOnlyNet`: only that net lit (locked, as a click on its trace locks it; every
  component selected let go of and the highlights rebuilt - one selected only on the schematic kept
  its nets lit), on the
  board read again first when the pane's saves left it behind; while the board's KiCad data is still
  loading it WAITS for `KiCadSettled` (the load lets go of every locked net), and a board load drops it.
  **Every other net is listed last** (owner request, 2026-11-01: "all other nets not already used ...
  below the 'Suggested' ones, so all nets will be visible in here"; `ImportantSignalSuggestions.OtherNets`,
  `OtherNetsItemsControl`): each with the name it would be added under in a box (owner request, 2026-11-01: "a proposed net
  name in an input field"; `ImportantSignalSuggestions.StartingNameOf`), "Show on board" and "Add".
  A board has hundreds, so the list is a `VirtualizingStackPanel` and changed in place.
  **Credits know who is at the keyboard** (owner decisions, 2026-10-26: "Yes, let us try that", "Do it
  now"): a credit name and contact are REMEMBERED (`UserSettings.CreditName`/`CreditContact`, set
  together by `RememberCreditIdentity` - a blank name changes nothing; NEVER the contact email, since
  credits are shown to everybody). **The Credits part has no "Add me"** (owner decision, 2026-10-29:
  "Remove the button entirely - there is already the 'Add credit' button") - the name is remembered at
  Submit from the credit sent (`TabDrafts.RememberWhoIsCredited`), and used for the credit a draft's first change
  makes and by "Submit this model". **The credit for the work sent is a row of "Board: Credits" since 2026-11-15**
  (the Submit dialog offered it from 2026-10-26 until then - see "THE CREDIT FOR A DRAFT'S WORK" above;
  `CreditSuggestions.For` still says what the work is, each kind of change its category in the board's own
  spelling). A credit naming "Unknown" (no credit wanted) remembers nothing.

- **THE DRAFT'S ERRORS AND WARNINGS STAND WHERE THEY ARE** (owner request, 2026-11-04: "move the error and warning badges to where the
  problem is. E.g. if there are errors in 'Component: Basics' then there should be a badge there ... and then those errors and warnings should be
  clearly visible in there"; two counts in the header until then; `TabDrafts.Problems.cs`, every rule `ContributeProblems`). **Every problem has ONE
  entry of the left column**, by the sheet and row the checks report (`EntryOf`; "Component images" by what its row is, a highlight on the images, what
  no entry is about on "Overview", which says it in a panel of its own - a new sheet with no place fails `ContributeProblemsTests`). **"Overview" HAS THEM ALL, the entries below it their own**
  (owner request, 2026-11-04: "the 'Overview' entry should show all errors and warnings, and then you can see the details per entry in the list below"; `CountsShown`): its badge the
  draft's total, no panel saying so over its page (owner request, 2026-11-04: "The user can scroll down and see exactly where the issues are"), and **each of its panels has its own in a panel of their own right under its headline - how many, then each, a component's with "Open [U7]", and "Show in the table" - but on "Components", whose lines each open their component** (owner requests, 2026-11-04: "the error and warning panels should be shown specifically inside those panels and then detail the issues in there also"; "encapsulated in its own panel, as now the text is kind of mixed with the normal text"; `ShowStatusProblems`, `Border.StatusProblems`). Nothing is left out for being said another way there; the components marked nowhere are one sentence and a button each in that panel (`UnmarkedGroup`, not bold), not the same sentence eleven times, and **a component with a row per region is ONE warning, on its first row** (owner decision, 2026-11-04: "it is ONE physical component only"; `CheckHighlightCoverage`, a mark belonging to the label - "no category" stays per row, as each row has its own); a list's line in red counting rows left incomplete goes once the errors say them (`WithProblemsOf`). **A problem named by its row** (`ContributeProblems.TextOf`: "This credit has no Name or handle" says nothing in a list of three), **its region said whichever way, and "Open" shows that region** (`RegionToOpen`, all of CRT's, as the buttons under the list pick it; code review, 2026-11-04: a page lists the region shown, so a row of the other was counted on the entry and on no page - "Files" and "Links" list every row, so nothing switches for those). **WITH A COMPONENT SELECTED, A COMPONENT'S ENTRIES AND PAGES HAVE THAT ONE'S ALONE** (owner request, 2026-11-04: "I do not want to see any warnings or
  errors for other components"; `OnEntry`) - nothing wrong, no panel; with none selected they have every component's, each line with "Open [U7]" - that component, on that page. **EACH COMPONENT'S ROW IN THE LIST ON THE
  FAR LEFT SAYS ITS OWN** (owner request, 2026-11-04; `CountsByComponent`, `ComponentListItem.Problems`), changed on the row as it stands - a row made again lets go of the selection and the list scrolls back - in a column at
  the row's end, so a long name leaves them in sight; on no other tab. **"With issues" over that list narrows it to those with any** (owner requests, 2026-11-04: "only show components with either a warning or an error", and "I only want to see this checkbox when it at least has one component with an issue"; `ComponentsWithIssuesCheckBox`, there on this tab alone, the size of the "Labels visible" panel's, after its text, a press anywhere on the row; `thisBoardsOnlyWithIssues` per board for the run, "Clear" lets go of it): **what is being fixed stays listed until another is picked**, as the table keeps the row its cursor is on; one picked with nothing wrong goes as it is ticked, the pane staying on it; **the last issue gone takes the tick with it** - left ticked underneath, the next warning would narrow the list by itself. **Under the page's headline a panel says what they are** (owner request, 2026-11-04: "should come below the headline everywhere"; `EntryProblemsPanel`, moved to `ComponentPane.ProblemsHost` or `NoComponentProblemsHost`, under a component's buttons so those stay put; not over a table, which marks its cells and has its pills). **Read with the drafts' list** (`DraftStatusReader.ProblemsCached`, the very same object while nothing moved), so it follows a save, a second after a
  change; what a page marks at once stays its own. **The header says no count of a new board** (owner request, 2026-11-04: "New board, 3503 rows so far - I do not think we need this text at all";
  `HeaderSummary`, nothing for one); "My drafts" and the Submit dialog say "New board", and a published board's "N rows changed" stays.
- **What belongs to the component shown goes as another is shown** (code review, 2026-11-02;
  `LetGoOfWhatIsOfTheComponentShown`): the new baseline being filled in, a capture with it, the pane's
  message line; the same component read again keeps them. **A pane edit keeps each row in its own place**
  (`ComponentPaneEdits.ReplaceInScope`): kept rows stay, freed places go to new rows, and a real reorder
  takes the places in turn - shipped chips alternate PAL and NTSC rows. **Enter on the new-component form
  adds only from its label and category boxes, never with a drop-down list open** (`AddOnEnter`). **An undo
  or a redo of a rename is followed by what that very step renamed, never by a record of renames**
  (`FollowRelabelInDraft`, `ComponentRelabel.Between`; code review, 2026-11-02): which component a label means
  depends on where in its history the draft stands, and no record could tell a new U1 from the old U1 undone
  back. **A pane save that fails stops "Show on board", lighting a net and the picture tools, and the pane says so**
  (`SaveAndHandOverBoardOnScreenAsync`). **Opening the pane or the table reads the draft off the UI thread,
  under the BusyOverlay** (`ReadDraftToOpenAsync`). **A draft made only to look whose action opened nothing
  goes as that action ends** (`OnCurrentDraftAsync`); an earlier one left behind goes as the next look
  starts, and as CRT closes whichever board is shown. **One holding nothing but a step to redo stays
  while CRT runs, and goes as it closes** (owner request, 2026-11-02; `thisLooksKeptForRedo`): the Redo can
  still bring the change back, and it ends with the run.
- **No action asks whether to make a draft - it is made** (`Main.EnsureDraftAsync`, `Main.FirstDraft.cs`;
  "Edit board as draft" and `DraftExistsWindow` are gone): seeded from the published FILE
  (`DraftSeeder.SeedFromPublishedFile`) under the BusyOverlay, after the API revision is asked
  (`AskApiRevisionBeforeFirstDraftAsync`); a covered tab, or a seed that fails, makes nothing and says
  why on the tab's problem line (`TabDrafts.ShowDraftProblem`). A draft made meanwhile counts as made.
  **A draft made only to OPEN something - a component ("Edit component" is on everybody's
  popup), a board part, the table - goes again when that closes with nothing in it**
  (`TabDrafts.LetGoOfDraftMadeOnlyToLook`; code review, 2026-10-26): nothing waiting to be saved, no
  change against the published board, never a new board's, never one there before - **nor one holding
  its rows in another ORDER** (`BoardRowOrder`; code review 2026-10-28: pictures moved and the draft went
  with the new order). **Until its first change it is not shown as a draft at all** (owner request, 2026-11-01: "It should
  not show it as draft until I have done my first edit, whatever that might be"; `TabDrafts.ShowsAsDraft`, `IsUntouchedLook`):
  no row, no "Discard draft", no red tab title, the no-draft line in the header - though its folder exists and what was
  opened stays open on it (`ApplyTableMode`). Its session's `Changed` shows it at once; a write the session does not see is
  found as the list is read again. Quitting lets it go (`LetGoOfUntouchedDraftOnQuit`), and so does installing an update, once
  the download is in (`Main.BeforeUpdateRestartAsync` - the restart exits without a Closing event; code review, 2026-11-01), closing
  what is open on it, as that restart can still fail (`LetGoOfUntouchedDraftBeforeRestart`).
- **ORDER IS A CHANGE** (owner decision, 2026-10-30: "a change of (any) order should also be submitted as
  a change"; CRT.Data's `BoardRowOrder` - the lists of `ReviewSummary.AllSections` but the component
  highlights, whose order nobody sees, and the credits, whose order the server keeps by date at every publish -
  so their table rows cannot be moved either, `BoardTableSheet.RowsCanBeMoved` (code review, 2026-11-16); only
  rows BOTH boards have are compared). It is counted BESIDE
  `BoardDataDiffer`, which still counts rows (a moved row is none added, changed or removed - the table
  colours none). **Component images are compared as a board file holds them, the pictures first and the
  scope baselines after them, each kind among its own** (`AsAFileHolds`; code review, 2026-11-01: a
  baseline dragged among the pictures was said to be an order the save then lost); and **"Undo changes
  to [U8]" puts each row back where it was** (`ComponentRevert.Restore`/`RestoreImages`: a component's
  rows that do not stand together went back together, an order change nothing could take back).
  **A component's OWN rows in another order are a change of it** (`BoardRowOrder.ComponentsReordered`;
  code review, 2026-11-02: its links dragged read as unchanged): "Draft" in both lists (`ComponentRevert
  .HasChanges`, `BoardDraftSummary.FromChanges`), a line of its own in "Review changes" and an "Undo changes
  to" that takes it back. **One only moved past another is none** - a category dragged would mark every chip
  of it - and is the list's line under "The board". It is
  asked by: the draft's row and Submit (`DraftOtherChanges.Reordered`, against the published board
  as rows are counted), "Review changes" and the Submit dialog ("Order of the files changed",
  `DraftChangeSummary`), the board parts' "Draft" mark, retirement (a draft in another order is NOT
  retired), and the maintainer's side - the server's summary (`ReviewChangeSummary.ReorderedSections`,
  the wire's `reorderedSections`), a line above the submission's table (`ReviewNotInTable`) and the
  board's History (`SubmissionChanges.Reordered`). The server publishes a submission's rows as sent, so
  the order reaches the published board with it. **"Bring my draft up to date" keeps a section the
  contributor reordered in their order** (`DraftRebase`, code review 2026-10-30 - it took the update's
  and the reorder was lost); a section left in the base's order follows the update's.
- **"Board name" is the left column's first entry and a page of its own** (owner request, 2026-11-01: "how
  to edit those details again afterwards - I think this should be the very first item";
  `TabDrafts.BoardName.cs`, `BoardNamePanel`). **The fields and every rule about them are ONE control,
  `BoardNameFields`, shared with "Add a new board"**. **A new board's names and notes change there until
  it is sent for review.** Its names ARE its identity and its folder ("<Manufacturer>/<Hardware>/<Board>/
  board.json"), so a change moves the draft (`DraftBoardRename`: the folder whole, then the marker and the
  board file; never over anything, all or nothing, capitals alone through a name in between, emptied parents
  removed; a file held for a moment is waited for, as `FileReplacer` waits - Windows will not move a folder with
  a file open in it, nor replace a file something has open, and CRT's own reads or a virus scanner hold one so;
  the move and `DraftMarkerStore.Save`, 2026-11-02). What the draft holds is settled first; its session closes only once the folder has moved, or its
  names changed - its Undo steps go then, which the page says, and never for notes alone or a rename refused (code review, 2026-11-01). **`Main.AfterBoardRenamed` carries over what this machine files under "{hardware}|{board}"**
  (`BoardKeyMove`: settings - `UserSettings.MoveBoard` finds every "...ByBoard" dictionary BY THAT NAME, so a
  new one follows by itself and `BoardKeyMoveTests` proves it - traces, workbooks, devices) and shows the board
  by the steps a board just made takes. **A published board's name is only shown**, why said, and no
  draft is made (owner decision, 2026-11-01: "a published board should not (for now) be renamable" - the
  server and every CRT find it by the name, so renaming one would need the server). **Sent for review, a new board keeps its name while a maintainer has it**
  (under a new name a submission would be a second board). **Only a decision against it frees the name**
  (`SubmissionReceiptPresenter.IsDecidedAgainst`; code review, 2026-11-01): accepted and published are final too, and the
  board then reads as published (`IsInPublishedData`) on a machine that has not synced it yet. Never while a picture tool is on.
- **"Board status" is a panel per part of the board, new or published** (owner request, 2026-11-01: "each
  point in its own panel with a headline, then an explanation what this is about, a button for it and
  lastly also a status where it will count the data for it, if any ... some coloring and the checkmark icon
  or a 'missing to do' icon"; it replaced the new board's checklist and "What's missing";
  `TabDrafts.Readiness.cs`, every rule and word `BoardStatusPage`). Board name, Regions, KiCad data, Important KiCad signals,
  Schematic images, Categories, Files, Links, Credits - and Components last (owner request, 2026-11-03; the enum's order is the page's). **Every error and warning is said on the panel it is
  about** (owner request, 2026-11-01: "it should have the errors and warnings directly per section"; `BoardStatusPage.PartOf`
  by its sheet, a highlight's the images'; the checks `DraftStatusReader.ProblemsOf`, on the draft held in memory, off the
  UI thread): the first `ListedAtMost` in full, the rest counted, and "Show in the table" on its sheet (none on "Components"). A warning leaves no
  panel done or optional, an error makes it one. They stand in a panel of their own under its headline, counted (`ShowStatusProblems`). Only what is about no part keeps "Errors and
  warnings", first, only while there is any. **A panel is Done, ToDo, Error or Optional** (`BoardStatusState`
  - by what the board holds, never a box ticked), its frame and icon saying so (`Border.StatusPanel`; the
  icons differ in shape too), a line off in its tone. **The KiCad project is optional**: without it its panel
  and the signals' are Optional, nothing held against the board. **The Schematic images panel counts in the
  owner's words** (owner decision, 2026-11-01: "25 images known by KiCad data", "4 images added", "2 KiCad files
  mapped", "1 KiCad file aligned" - a picture card says "Associate KiCad file"): what is counted is the views, so a
  PCB file - ALWAYS read as two, its top and its bottom, `KiCadRawProjectLoader.BuildProjectViews` - is 2 images
  and, both sides mapped, "2 KiCad files mapped". **"Net" is one connection**, a netlist the list of them (the
  Schematics tab's "Netlist names" panel became "KiCad nets" that day). **"Can be marked automatically" is a footprint or a
  schematic symbol to mark from** (`BoardKiCadFacts.Markable`, each component once). **"Not on the board yet" is the KiCad data's components the board has none
  of** (owner request, 2026-11-01 - on the KiCad panel too, the very list "KiCad data" shows, `KiCadReferenceMatcher.Build`'s
  `componentReferences`; "not labelled yet" until then, which is NOT "not marked": a component can be on the board and marked
  nowhere). **Under Schematic images the suggested matches, under Components what
  each lacks, a button per component** (`BoardReadiness.Missing`'s groups, the first `ListedAtMost` named).
  A row with a field it needs empty (`BoardRowRequired`) is an Error on its list's panel. **Worked out ONCE per board shown and when the page comes back** (`ShowStartPanel`;
  ShowBoard skips its own when that did it), never on every `RefreshDrafts`, and **not while the tab is off
  screen** - then when it is shown (`IsOnScreen`, `ShowReadinessIfStale` from `OnAttachedToVisualTree`; code
  review, 2026-10-26); from the SESSION's content when the board has one (the pane's saves leave the board
  shown behind). **Working it out changes nothing in the draft** (`ShowStatusOfAsync`; code review, 2026-11-02 - see "A NEW BOARD'S
  CREDITS"). The KiCad facts arrive a moment later through `ReadBoardKiCadAsync` **into the same panels**:
  every panel and button is made once and changed in place (`CreateStatusRows`, `InPlaceList.Sync`) - a control
  made again under a press threw the click away; a newer ask wins (`thisReadinessAsk`). A board's last facts
  and KiCad files are KEPT and shown while they are read again; "not known yet" is said, no count guessed.
  **KiCad files that could not be read are NOT empty KiCad data** (`BoardKiCadFacts.Read`): an Error on the KiCad
  panel. A new board whose draft cannot be opened shows no panels.
- **The KiCad components added to the board** (step 3's slice 3b, 2026-10-26 - the plan: "one press
  adds every KiCad component that isn't on the board yet"; the rule CRT.Data's `KiCadBoardComponents`,
  the KiCad types handed over by `KiCadComponentTable`, the one implementation
  `TabDrafts.AddFromKiCadToAsync`). **Since 2026-11-01 THE KiCad IMPORT ADDS THEM** (owner request: "I
  instead do think it should add all components when importing the KiCad data ... Have checkbox if it
  should add all data automatically also?"): while "KiCad data"'s **"Add the KiCad components to the
  board"** is ticked - ticked until unticked, remembered (`UserSettings.KiCadImportAddsComponents`,
  handed in as `TabDrafts.KiCadImportAddsComponents`) - an import runs it as part of its queued change
  (`KiCadDataPanel.AddKiCadComponents`, the panel catching up as the change ends, the report's labels
  following); the summary says what came of it and offers the rest, **"Add N components from KiCad"**
  (`KiCadImportSummary.AddComponentsButton`). Board status's "Add N from KiCad" (the components step's
  button, and its gap) went. **The components are the FIRST PCB file's footprints, once per reference** (a project
  with no PCB, its symbols) - never a placeholder ("REF**", "#PWR", "U?"), a footprint with no numbered
  pad (a logo), a mounting hole (what a footprint IS, by its library or own name - owner report, 2026-11-01: a D-sub's
  "..._MountingHolesOffset8.20mm" is a connector, and the Open128 lost four), a fiducial or a net tie; Board status counts the
  very same ones (`BoardKiCadFacts`). **The category is what the live boards use for the reference
  prefix** (measured on the stable tree: C Capacitor, R/RP Resistor, U*/IC IC, CR/D/DP Diode, CN/P
  Connector, Q/TR Transistor; the rest Misc). **J is a jumper, Misc** (owner decision, 2026-10-31: "the
  'J' component should be a 'Misc' category, as it is a jumper" - 30 of the live boards' 32 J parts, and
  every J of the shipped KiCad projects; KiCad's own libraries' J connector is changed by hand). **The package only when the footprint's NAME says it and its pads agree** (a name STARTING
  "DIP16", "PDIP-40", "DIP-14_W7.62mm" with that many pads - "SOIC-DIP-8" and "Oscillator_DIP-14" are
  none; a 24/28-pin DIP "wide" by W15.24 in its name or pin 1 and the last pin 600 mil apart; SIP and a resistor array; TO-92
  and TO-220 with three pads; **since 2026-11-03** (owner request: "what package is a resistor? Or a ferrite bead or a capacitor?" -
  read off the six published boards' footprints, `ComponentVocabulary.Packages` growing with them; 1,206 of their 1,506 footprints get one):
  DO-35, DO-41, HC-49, HC-18, a pin header, a three-legged "EMI filter", and on two pads Axial, Radial or Disc as the name says - a resistor,
  ferrite bead, inductor or diode by its name, and a resistor whatever its footprint is called; "SMD" or "0805" in a name, or "SMD" in its library, says otherwise, a resistor array too) - else
  empty: **"CAP_P5.08mm" says only its pitch** (KU-14194HB's 125 capacitors). The value is KiCad's ("~" none). A
  component with a package gets its PINS (`KiCadPinTable` - "Fill pins from KiCad"'s; the net never stored),
  one with a datasheet that is a web address (the symbol's, else the footprint's; `TextLinkFinder`'s
  shapes) a "Datasheet for <value>" link. **ONE step** (`DraftStepWording.ComponentsFromKiCad`), placed
  by `ComponentPlacement` - **a category the board does not have goes where the alphabet puts it** (owner request,
  2026-11-03: chips first until then; `KiCadBoardComponents.IndexFor`, the board's own rows staying where they are) - saved at once under the BusyOverlay - **counted
  and named on the draft as the change finds it** (`DraftEdits.OpenForChangeAsync` first: a file
  written outside read, what editors hold handed over); only a change reads the board on screen again.
  What came of it is said over Board status's panels (`BoardReadiness.AddedFromKiCad`) **only while the draft
  is the content it was said of** (`ReadinessNote` - an Undo takes it); no draft to open is said on the
  tab's problem line. The
  loader reads each footprint's name, value and datasheet (`KiCadPcbFootprint.FootprintName`/`Value`/
  `Datasheet`). On the shipped KiCad data every chip gets its package but 250469's PLA (its own footprint).
- **"Mark all automatically from KiCad"** ("from KiCad" on the button since 2026-10-30 - owner request:
  what it marks from was not clear; `PictureToolWording.MarkAutomaticallyButton`; **a picture with marks already asks first**,
  saying they stay and how many get one - owner request, 2026-11-01, `MarkOverMarksWindow`, `TabDrafts.AskBeforeMarkingAsync`;
  nothing marked or nothing left to mark asks nothing, nor does the marking after aligning) (step 3's slice 3c,
  2026-10-26 - the plan: "on aligned PCB pictures,
  Mark all automatically draws each component's rectangle from its footprint"; `Handlers/Geometry/
  KiCadFootprintMarks`, `TabDrafts.MarkAutomatically.cs`): a green button on each picture card in the
  Pictures part, on for a picture with a CAD name AND a calibration in the draft (`KiCadFootprintMarks.Plan` -
  the first thing missing is said under the part's heading). **A SCHEMATIC SHEET IS MARKED TOO, FROM ITS SYMBOLS** (owner
  decision, 2026-11-04: "Yes, go ahead with all 3" - passed over until then, as having nothing to mark from; `KiCadSchematicSymbol.Extent`,
  `KiCadFootprintMarks.ShapesOf`): a rectangle per UNIT drawn on it - what the unit draws with its pin stubs, not its reference or value text,
  hidden pins left out - so "components" in what is said counts each once (`ComponentsIn`), and a chip marked in one unit counts as marked. A
  point of a library symbol lands by `KiCadSymbolPlacement`: **turned first, flipped on the sheet after, an order MEASURED** (pin tips on wires on
  every shipped project, 100% and 94% against 29% and 53%). **Never a footprint's or a symbol's rule apart: both go through
  `KiCadViewFootprints`** (`ByLabel`, a list per label). The card is
  its name AND its image file (`KiCadFootprintMarks.PictureRow` - of two pictures of one name, the one
  pressed; code review, 2026-10-30), as for its traces; the Schematics tab's picture tools still go by
  name, as its highlights and alignments are filed. **The board's
  world bounds and the mapping onto the picture are the Schematics tab's own** - its
  `GetKiCadPcbWorldBounds`, `MapKiCadWorldToImagePixel` and `MapKiCadWorldLengthToLocal` call
  `KiCadFootprintMarks.PcbWorldBounds`/`WorldToImagePixel`/`WorldLengthOnPicture` (the last the card
  previews' trace width too) - so a rectangle lands where the copper is drawn; never a second copy of any.
  A rectangle is the footprint's pads (each turned by its own angle) with 0.5 mm around and at least 2 mm
  across, in whole pixels cut to the picture (a corner a hair off a pixel IS that pixel - float noise
  added one). Only components the board HAS, seen from the picture's side (a through-hole pad from both,
  a surface part from its own), with NO mark on the picture yet - a mark drawn by hand is never moved;
  ONE step (`DraftStepWording.ComponentsMarkedFromKiCad`), worked out on the draft as the change finds
  it, saved at once. **Never while a picture tool is on** (`Main.IsPictureToolOn`; code review,
  2026-10-26: the label editor's Done writes its picture's rectangles as it holds them, and the marks
  went without a word). Nothing marked is said for what it is (`KiCadMarkPlan.WhyNothing`: no components
  yet, no footprint on the picture, all marked already), and the note under the part goes once the draft
  moves on (`DropPicturesNoteIfMovedOn` - an Undo takes it).
  **A KEY OR A DRAG WHILE ALIGNING REBUILDS NOTHING** (owner report, 2026-11-06: "incredible slow ... not always react when I use the
  keys"; measured 75-265 ms per arrow key, 37-60 ms of raster per drag frame): the box moves by `OverlayTransform` alone, a board of more
  than 500 primitives drawn from one picture of the overlay while dragged or a key is held (`KiCadOverlayRenderControl.DrawFromSnapshot`,
  every position `OverlaySnapshotGeometry`) - **taken again once the view needs more than it holds** (`StillCovers`; code review,
  2026-11-07: kept across moves, a band of traces went missing past its margin) - rebuilt once 400 ms after a resize or flip settles; the box itself is drawn untransformed. The
  runtime cache's scope key is the one computed at load - it stat-ed every KiCad file once per net. **The arrows (and Escape) reach the box
  from anywhere in CRT's window** while the tool is on and the tab shown (`Main.KeyIsForKiCadAlignment`, `TabSchematics.TakeKiCadCalibrationKey`)
  - never from a text box, nor an open drop-down (code review, 2026-11-08: Escape there ended the alignment, the list still
  open). A held key's repeats were lost behind the rebuilds: Avalonia 12.1.4 ignores Windows' repeat count.
  **DrawImage's SOURCE rectangle is in the image's PIXELS, never its DIPs** (owner report, 2026-11-06, a display at 125%: the traces
  "zooming slightly" as a marker was grabbed; `OverlaySnapshotGeometry.SourceRectOf`): Skia takes it as it is
  (`WriteableBitmapImpl.Draw` -> `Canvas.DrawImage`), and the picture, taken at the screen's scaling, is 80% as many DIPs as pixels
  there - so `new Rect(bitmap.Size)` drew 80% of it over the whole area. Headless tests run at 100%, where the two are one number.
  **WHILE ALIGNING ONLY THE SIDE BEING ALIGNED IS DRAWN**, whatever "Show opposite side traces" says (owner request, 2026-11-03: "if I am
  aligning the top PCB, then I only want to see traces from the top"; `RenderKiCadPcbGeometry`) - a through-hole pad is on both sides, so it stays.
  **AND NO COPPER POUR, whatever "Show zones" says, which is not offered then** (owner request, 2026-11-05: "NOT include any ground plane, as it is hard to
  align those nets"): every zone, by what is drawn and never a net's name - measured, the pours are on "GND" or "Earth" and on "+5V" too. Each net's tracks and pads stay.
  **NOR ANY WORKLOG, whatever "Show worklogs" says** (owner request, 2026-11-07: "When I am aligning KiCad data, then I do not want to see any
  worklogs on top"; `TabSchematics.FollowAligningInWorklogOverlay`, from `FollowPictureTool` as the calibration starts and ends): the overlay
  is hidden, never cleared, so it comes back as it was.
  **A SHEET BEING ALIGNED SHOWS EVERY WIRE, NAMED OR NOT** (owner report, 2026-11-04: "it has no traces in the alignment that I can align
  to" - the Open128's "Power", 221 wires and none drawn; `everyWire`). Half-drawn sheets were aligned off by up to 11% and said nothing.
  **A POWER SYMBOL IS A NET LABEL** (`KiCadSchematicLabels.Power`, `ExtractSchematicPowerLabels`: flagged "(power)" with a power_in pin, so never PWR_FLAG,
  whose pin is power_out; its Value, and its pin's name where that differs - 250469's "9V_UNREG" has a pin "+9V_UNREG", what its PCB calls the net): the
  Open128's wires on a net went from 1,556 to 2,447 of 3,083. **`SheetWorldBounds` MUST LEAVE THE POWER LABELS AND THE SYMBOLS OUT**: every alignment
  ever saved is relative to it, and growing it would move them all. `KiCadSheetNetAliases` does not take them either.
  **"Align KiCad"'s Done MARKS THE PICTURE BY ITSELF, without asking** (owner request, 2026-11-01 -
  "OK, make that"; `TabDrafts.MarkAfterAligningAsync`): every picture aligned with Done (or "Done - next
  picture") on a tool the Contribute tab asked for is told (`TabSchematics.AlignedFromWorkspace`, only
  after the alignment SAVED) and kept by Main (`thisAlignedToMark`, cleared as a tool starts); once the
  tool hands back to the Contribute tab, each of the board still shown is marked as "Mark all" marks
  (`Main.MarkPicturesAlignedAsync`) - but on its first alignment a picture with ANY mark already is left alone
  (its marks were drawn; another round is asked for with the button - `KiCadFootprintMarks.HasMarks`), and what came of it says the alignment
  is in too (`PictureToolWording.MarkedAfterAligning`). The board shown is asked before EACH picture
  (code review, 2026-11-01: each is marked on whatever board is shown then). ONE step per picture, which
  Undo takes back. "Mark all" stays for later rounds. **ALIGNED AGAIN, THE MARKS KiCad DREW MOVE WITH IT** (owner request,
  2026-11-01: "if I then again do the Align KiCad then it seems it will not readjust the components, which I think it
  should"; `KiCadFootprintMarks.Realigned`, the alignment before handed on by `AlignedFromWorkspace`): a mark exactly where
  its footprint or unit lay under the alignment before goes where it lies now (each mark answers for ONE place: two units cut to the same pixels
  part), one now off the picture goes, a component newly on it
  gets one (only newly: one that lay on it all along with no mark had it deleted on purpose, and it stays deleted); a mark
  anywhere else was moved or drawn by hand, and stays. No mark of KiCad's on the picture: left alone. ONE step.
- **The Delete key deletes every rectangle selected in the label editor**, as ONE step of its undo (owner request, 2026-11-03;
  `TryDeleteSelectedLabelEditorHighlights`) - not under a modifier, a drag or the new-label prompt, and not with the
  focus in the component filter, outside the tab, where the key is the box's (`MainPictureToolsTests`).
- **The label editor lists the components not marked on its picture** (slice 3c - the plan: "Photos and
  scanned schematics use the label editor as today, with the unmarked components listed beside it";
  `TabSchematics.LabelEditor.Unmarked.cs`, `UnmarkedComponents`): IN the picture tool's bar (the editor
  only starts from "Mark components"; over the picture's corners it covered Global settings), one button
  per label, changed in place. **One picked names the next rectangle drawn** - label and category, no
  prompt (`AddDrawnLabelEditorRectangle`); picked again it is let go; an undo puts a component back.
  **Done asks a category only of a label that makes a NEW component** (`LabelEditorBoardWriter
  .IsNewComponent` - the save's own rule, in the region it saves in; code review, 2026-10-26): it asked
  every rectangle, and one of a component with no category - picked, or marked automatically - could not
  be saved at all.
- **Suggested matches** (step 3's slice 3d, 2026-10-28 - the plan: "Match: suggested pairs ("...Top.png"
  with "PCB Top") to confirm"; the rule CRT.Data's `SchematicCadNameSuggestions`, the views as
  `BoardKiCadFacts.ToMatch`): under Board status's Schematic images, each picture with no CAD name and the
  view no picture has that its NAME or its FILE's name says it shows - the same words, a side said in
  words (top/front, bottom/back/solder) or KiCad's plot spellings (a name ENDING ".F"/".B", the layer
  "F.Cu"/"B_Cu" - **never a lone letter**: "C64 Rev B" read as the bottom, code review 2026-10-28 - nor a
  revision or model letter after a dot, "Rev.B") for a picture that is no
  schematic, a sheet's name ENDING the words (KiCad plots "<project>-<parent>-<sheet>.png"). The surest
  first; **two pairs equally sure of one picture or one view suggest neither** - no suggestion beats a
  wrong one confirmed without looking. Measured on the five live KiCad boards, CAD names taken away: 34
  suggestions, each the board's own (`SchematicCadNameSuggestionsTests` holds them). "Use" takes one,
  "Use all N" every one - ONE step either way, only what the draft can still take
  (`SchematicCadNameSuggestions.StillOpen`), saved at once; the rows changed in place (`InPlaceList`).
- **"Done - next picture"** (slice 3d - the plan: "Align: opens calibration on the Schematics tab with a
  Done - next picture button"): on the bar while aligning a picture the Contribute tab asked for, when
  another picture has a KiCad view and no alignment in the draft (`PictureToolStart.NextToAlign` - the
  next after it, round to the start). The alignment saved, the next picture is asked for BEFORE the bar
  follows, so no end is told and CRT stays on the Schematics tab; a failed save stays on this picture.
  **Main starts the next one** (`AlignNextRequested` -> `Main.AlignNext`): a board read again that waited
  for the tool is read THEN, with the next picture to come back to, and the tool started by that load -
  run as the tool went off, its reset forgot the next picture halfway.
- **"Did you mean Commodore?"** (step 3's slice 3e, 2026-10-28; CRT.Data's `SimilarNames`, `NewBoardWindow`):
  under the new-board form's Manufacturer and Hardware boxes, a name close to one CRT has - the same
  letters, digits and "+" without regard to capitals or punctuation, or a slip away (1 letter for 4-7, 2
  for longer; never in 3 letters or fewer, **never one that changes the model** - its numbers, "+" signs
  and the letters after the last digit: "Commodore 65", "C128D", "Amiga 500+" are other machines) - with
  "Use <name>". A machine is known by its listed name AND its folder ("C64" offers
  "Commodore 64": typed as the folder, a board came under a second hardware in the drop-down lists - the
  form's example was "C64", now "Commodore 64"). Two names equally close offer neither. Never blocks Create.
- **Files dropped on "Board: Schematic images"** (slice 3e; `TabDrafts.Drop.cs`, the rule `BoardDrop`). **ONLY THAT
  PAGE TAKES THEM** (owner decision, 2026-11-03: "it should not allow to drag any schematics into" the Overview page -
  "it is not the logical place to do this"; anywhere on the tab until then): every other page refuses the drag, so the
  pointer says it. They go in as "Add schematic image(s)" adds them (`ComponentPane.AddPicturesAsync`); a folder with no
  KiCad file but pictures at its top is those pictures. A KiCad project has its own drop target on "KiCad: Files"
  (`KiCadDataPanel`) - dropped here, FOLDER or file, it is told so and no image in it is taken
  (`BoardDrop.KiCadGoesElsewhere`). **Everything dropped counts, and what is left out is said** (`BoardDrop.Note`, on the
  tab's line; code review 2026-10-28 - the first folder decided alone): every picture - loose, or at any folder's top -
  goes in together. **A hidden file is
  never a picture nor a KiCad file** (`ContributionPackaging.IsAddablePictureFile`, the scanner's walk -
  second code review, 2026-10-28: macOS's "._IMG_0001.JPG" beside every picture on a USB stick became rows
  the server refused at Submit). The dropped folder is walked ONCE (`KiCadRawFileScanner.Probe`). A folder with neither
  is said on the tab's problem line (an older KiCad's or EAGLE's project told what to do). Read under the BusyOverlay,
  **taken only by the board it was dropped on and only while the page is still open**, and **never under "CRT has to be
  updated"** (the cover lies inside the tab, so a drop reached it).
- **The KiCad import's summary** (slice 3e - the plan: "drop the project folder and get a summary of what
  was found, what was ignored, and what is left to do"; `KiCadImportSummary`, shown by the "KiCad data"
  panel). **What is left to do went on 2026-11-03** (owner request: "it should show elsewhere" - Board status says it).
  FILES - the board's KiCad files, **a line per kind, the number in bold** (owner request, 2026-11-03; so too what adding the
  components did, `BoardReadiness.AddedFromKiCad` - both carry `<b>` for `BoldRuns.ShowMarked`); FOUND - the first PCB's
  components (`KiCadComponentTable`'s, as "Add N from KiCad" counts them),
  its nets, the sheets; LEFT OUT - what the folder held that the import does not take, counted by kind,
  said only right after an import in that window that COPIED something (the folder is a path on the
  contributor's machine, stored nowhere); a schematic (.sch) or board (.brd) CRT cannot read is SAID with
  what to do - an older KiCad's (told by its FIRST LINE, `KiCadRawFileScanner.IsOlderKiCadFile`) to save it
  in a newer KiCad, another program's (EAGLE uses the same extensions) to import it into KiCad - such a
  project used to get only "No KiCad files in that folder". **The folder is walked ONCE** (`KiCadRawFileScanner.ScanSplit`: taken, left out, older KiCad), and
  **the walk, the copy and the report are ONE of the window's queued changes** under its wait (code review,
  2026-10-28: walked outside the queue, the window could close meanwhile and the import landed unseen).
  It is "KiCad data" alone since step 3; its KiCad part is `KiCadDataPanel.KiCad.cs`.
- **"Contribution in use"** (`Main.thisContributionInUse` - a draft, or unread news on something sent)
  is what the Drafts tab's visibility used to be: it decides whether CRT asks the API revision.
The folder also holds that flow's dialogs (`NewBoardWindow`, `NewBoardMaintainerWindow`,
`SubmitDraftWindow`, `DraftDriftWindow`, `MySubmissionsWindow`, `KiCadDataPanel` (a panel since
2026-10-30, not a window),
`DiscardDraftWindow`, `ForgetSubmissionWindow`, `RemoveSchematicWindow`).

- **The pictures are added, named, matched, ordered and removed ON THEIR CARDS** in the Pictures part
  (CRT 4.0 step 3, 2026-10-28 - the plan: "Pictures: today's Schematic images content, moved inline";
  owner: "do what is best for having the best UX for the user. It should be as easy as possible";
  `ComponentPane.BoardPictureList.cs`). **The "Schematic images" window is GONE**; `KiCadDataPanel` is
  "KiCad data" alone. "Add pictures" (or
  pictures dropped on the tab) copies each in at the board's top under a name of the board's own
  (`ComponentPaneFileNames.ForBoardPicture`), named after its file and never a name a picture has
  (`BoardPictureEdits`) - ONE step, saved at once; never a hidden file; **only the pictures actually
  copied get a card** (`DraftPickedFiles.Copied` - one locked or gone is said, code review 2026-10-28).
  **No card or thumbnail is read until that save is done** (`ComponentPane.thisFilesArriving`, from
  `AddToDraftAsync`; owner report 2026-11-01: a new board's pictures were grey boxes) - a copy lies in
  the draft folder until the save lists it and moves it into the store, and a read in between lost it.
  The name box renames on Enter or when left (Escape puts the name back) through `SchematicRename.Plan`
  and `ApplyWithFollow` - **never on a pause in typing** (`CommitHeld(fromTyping)`: a pause after "Top"
  saved or refused half a name). **A name refused stays in its box** with the reason, and the part
  stays open on it (`KeepsRefusedPictureName`) - "Board status", another part, a component or the
  table asked for (`ShowBoardStatusAsync`, `OpenPaneAsync`, `OpenTableAsync`); only another board shown
  closes it. The pictures'
  undo steps and "Review changes" say "Schematic image [Top] ..." and "KiCad view of [Top]"
  (`DraftStepWording`, `DraftChangeSummary`), and **"Delete"** ("Remove" until 2026-10-29 - the image
  leaves the board and its file the draft; the contributor's own copy is never touched) asks "Delete
  schematic image" with Undo to bring back what goes with it (`SchematicRemoval.WhatGoes`). **"Associate KiCad file"** ("Shows KiCad view" until 2026-11-01) picks the CAD name
  from the board's views - "Not associated" first, the rest alphabetically, numbers as numbers (owner request, 2026-11-03; `SchematicCadNameChoices`) -
  read by the host off the UI thread from the project the Schematics tab draws,
  ASKED by the pane when the part opens and again whenever the draft's KiCad files change while it is
  open (`KiCadViewsWanted`, numbered like the pins' ask - an older read is never taken;
  `TabDrafts.LoadKiCadViewsAsync` -> `UseKiCadViews`; the pane's board is set BEFORE it shows a part, or a
  read done at once was dropped); a view one picture has is LEFT OUT of the other pictures' lists, not
  greyed out (owner request, 2026-10-10; `SchematicCadNameChoices`). **Each card's drop-down list is
  changed IN PLACE** (`ApplyCadNameChoices`, `InPlaceList.Sync`) - a replaced ItemsSource lets go of
  the selection and the binding writes "nothing" back over the CAD name; a null pick is never a pick.
  Move up/Move down move one place (`BoardPictureEdits.Moved` - dragging went with the window). **A card
  is found by its name AND its image file** (`SchematicRows.RefOf`) - two rows can share a name, and by
  name alone a change went to the first and Remove took both. **Remove asks first when the picture has
  highlights or a KiCad calibration** (`SchematicRemoval`, `RemoveSchematicWindow`) - they go with it,
  and Undo brings them back. **A rename or a view picked changes its card IN PLACE**: a name commits as
  its box loses focus - on the PRESS of another card's button - and cards made again would throw that
  click away; only adding, moving and removing show the cards again.
- **"KiCad data" is a PANEL on the right of the Contribute tab, not a window** (owner request,
  2026-10-30: "I do not understand why the 'KiCad data' opens in a new window? ... it should just show
  up in the 'normal' content area"; `KiCadDataPanel`, the BoardFilesWindow until then, hosted by
  `TabDrafts.KiCad.cs` in `KiCadPanelHost`). ONE thing on the right at a time: opening it closes the
  table and the pane (what they hold saved), and opening either, or "Components", closes it; a NEW
  panel is made for each opening, as the window was. Its waits run under Main's BusyOverlay
  (`BusyOverlay.For` finds the window it is in) - it has none of its own; a test hosts it in a window
  with one (`KiCadDataPanelTests.Hosted`). **Each change it makes is caught up with AS IT ENDS**
  (`KiCadDataPanel.DraftChanged` -> `CatchUpAfterBoardFiles`: the row, the left column's count, the
  board on screen read again) - a window did that as it closed, and a panel can stay open while the
  contributor goes to the Schematics tab. **And it follows what moves the draft under it**
  (`KiCadDataPanel.FollowDraft`, from `TabDrafts.AfterDraftChanged`; code review, 2026-11-01): the
  header's Undo and Redo and "Undo changes to" stand beside it, so its labels, signals, summary and
  report are read again, queued with its own changes, and what the last add said goes. It has no Close
  of its own - another entry of the left column closes it. **Closing waits for its queue** (`WaitForChangesAsync`) -
  except another board shown or its draft discarded, which cannot be called off: it goes at once
  (`CloseKiCadNow`), its changes end by themselves and are still caught up with, and a draft made only
  to open it is let go of only when nothing is still being written into it. Quitting waits for it too
  (`SaveDraftEditorsNowAsync`).
- **Every change "KiCad data" makes to the draft is ONE queued change** (code review, 2026-10-10;
  `KiCadDataPanel.DraftChanges.cs`): applied to the draft held in memory and saved off the UI thread
  under CRT's BusyOverlay (`ChangeDraftAsync`), each after the one before it (a click whose press came
  before the overlay still lands). A test waits for `DraftChanging`.
- **What hangs on a schematic's NAME follows it in every draft write** (owner request, 2026-10-10;
  `DraftWorkbookStore.EditCore`): the sidecar files highlights and the KiCad calibration by schematic
  name, so a rename moves them and a deletion drops them - the server's own rule for a table edit
  (`SubmissionRowsBoard.FollowSchematics`: same image file, new name = a rename). A picture card's
  name box names its rename outright (`SchematicRename.Plan`, decided on the draft held in memory and handed in
  by `DraftSession.ApplyWithFollow`). **On a card the credit for the image follows too** (owner request, 2026-11-04; `SchematicRename.Apply`): a
  credit with "Schematic image" under "What" and the image's name under "Sub-category" - 59 live rows, none of another kind naming an image, so
  "Oscilloscope baseline" with "PAL" stays whatever an image is called. A name changed in a "Board schematics" CELL leaves "Credits" alone: the
  table is not built again for its own change, and the Credits sheet is a click away. A KiCad calibration is looked up without regard to
  capitals (`BoardComponentHighlightStorage`), like every other schematic name, and a write reads the
  sidecar's calibrations ONCE (`LoadKiCadCalibrations` - it parsed the file once per schematic, twice).
- **A renamed schematic image is followed by every user's own data** (owner decisions, 2026-10-10:
  "it must also change for everyone updating to this data ... in the board JSON file, as I do not
  want this data in Excel", with the image file "to be unambiguous"). **CRT follows the IMAGE FILE,
  not the name**: it remembers each board's images as last shown (`UserSettings.SchematicImagesByBoard`,
  name + file), and whenever a board is SHOWN `LocalSchematicRename.CatchUp` moves worklog areas, image
  orders, hidden images and the last image to wherever their file is now (`SchematicRenameLog.Resolver`)
  - a published rename, the user's draft rename, a draft discarded, a BETA push-back, a swap, a name
  given to another image. The board's `.json` carries a third root, **"Schematic renames"** (oldest
  first, `{From, To, File, Date}`), which the SERVER adds to at each publish
  (`ApprovePublishFlow.RenameLogFor`: same image file, new name) - nothing is sent with a submission.
  It is used only when CRT has nothing remembered for the board; then a name the board HAS stays.
  **Every sidecar writer passes the list on** (`BoardSidecarWriter` builds the whole file; a list it
  is not handed is gone).
- **The KiCad data panel lists every KiCad net** (nothing to click since 2026-11-01 - owner request: "drop
  that 'copy' option ... as this will not be useful", every net has its "Add" under Important KiCad signals;
  one an important signal uses is a FILLED green badge with white text - owner report, 2026-10-29: green text on grey was
  "almost impossible to see"; "The 45 nets in green ...", `KiCadImportedFiles.UsedNetNamesSentence`) and the Important
  signals rows naming no net. **With no import of the draft's own, its file list says whether the board
  HAS KiCad data** (`KiCadImportedFiles.StateLine` - owner report, 2026-10-29: "No KiCad data imported
  yet" on a board with published KiCad files). `KiCadNetNames.Resolver` IS the Schematics tab's Important signals panel's rule
  - change it there, never beside it. **Its whole report reads the files the Schematics tab draws
  from - the published "KiCad data" AND the draft's** (`KiCadRawFileScanner.ScanBoard`); its file
  list (what Remove deletes) stays the draft's. KiCad's "no net" is the LOADER's mark
  (`KiCadNetRef.IsNoNet`: a declared `(net 0 "")`) - a KiCad 9 net NAMED "0" reads the same by id
  and name.

- **The badge** (`Main.SubmissionChecks.cs`): `SubmissionReceiptStore.UnreadCommentCount`, the same
  number as "My submissions". Sent submissions are asked about at launch and every minute while the
  window is not minimised and something is open; each check is followed by the launch path (retire
  drafts, then `ApplyContributeTabState`) on `onFinished`, never `onChanged`.
- **A send that never reached a maintainer frees a new board's name** (code review, 2026-11-02;
  `SubmissionReceiptPresenter.NeverReachedReview`: no state yet or "uploading", unless the finalise request
  went and nothing has been heard since - `SubmissionReceipt.FinaliseSentUtc`), and answers no change
  request (`NewerForBoard`). **A listed board's FOLDER is taken whatever the board is called**
  (`BoardNameFields`). **A refusal's reasons are kept on the receipt** (`SubmissionReceipt.Findings`, state
  "rejected" only, its ERRORS only - `ReasonsRefused`: "rejected" is a maintainer's Reject too, and the server
  answers the warnings a queued submission held), which "My submissions" shows. **A receipts file that could
  not be read is never written over**: read again at the first write, and while only held at each minute's check and as
  "My submissions" opens (`SubmissionReceiptStore.ReadAgainIfHeld`, its card going once it is back - never from `All`, which
  every refresh reads); set aside as `<file>.broken` only when its contents are broken; while it is held or access to it is
  refused, what is recorded waits beside it in `<file>.waiting` (a token's only copy, code review 2026-11-03), which the next
  read that works takes in. **The fingerprint holds a new board's notes as sent** (`TabDrafts.FingerprintOf`).
- **What was just sent cannot be sent again**: the receipt keeps CRT.Data's `DraftFingerprint` (the
  workbook's VALUES, the sidecar's bytes, every draft file by path and content). While the draft
  matches its LATEST submission, Submit is greyed out with the reason - unless that submission never
  finished sending. An empty fingerprint never blocks. `TabDrafts.SubmitAsync` checks again after
  settling the table's edits.
- **The Submit dialog is no taller than its screen, and centred over CRT whenever its size changes**
  (owner report, 2026-11-01: "I cannot see the submit button", and its progress panel stood at the top):
  its panels scroll, the buttons below them (`SubmitDraftWindow.OnOpened`, `DialogPlacement`) - a window
  sized to its content keeps its top edge as it shrinks.
- **What a submit sends is the draft WORKBOOK read from disk** (`TabDrafts.BoardToSendAsync`) - the
  file its fingerprint is taken from. Never `DataManager.LoadBoardDataAsync` there: it answered from
  its cache (an image renamed for a board not selected in the drop-down lists went to the queue
  under its OLD name, 2026-10-11) and answers the PUBLISHED board under "view boards as officially
  published". `TabDraftsSubmitBoardTests`.
- **One board per submit** (owner request, 2026-11-15 - above, "THE CREDIT FOR A DRAFT'S WORK";
  `SubmitDraftWindow.Sending.cs`): **the dialog changes nothing in the draft**, so a send that failed says the
  draft is unchanged (`SubmitDraftWindow.NoConnectionMessage`) - its credit is a row the draft already holds.
  **One Submit at a time** (`TabDrafts.SubmitAsync`'s `thisSubmitting`, from the press to its dialog closed; code review,
  2026-12-07: a double-click during the off-thread check opened two dialogs for one draft).
- **A submission the server no longer knows reads "No longer on the server"** (404 after a board
  deletion or the data reset; `SubmissionReceipt.NotFoundUtc`): neutral colour, never blocks Submit,
  no BETA try, not reported on a discard.
- **The draft's header** (CRT 4.0 step 1's last slice, 2026-10-25, at the top of the Contribute tab
  since step 2; `TabDrafts.Header.cs`,
  `DraftHeaderState`): "Could not save - <reason>" with Try again when a save failed,
  Undo and Redo naming their step in the tooltip, "Review changes", and "Discard draft". **One
  `DraftHeaderState` per draft for the run**, compared by reference (`DraftListItem.ShowsTheSameAs`), so
  a save never rebuilds the row; every refresh reads it again (`Follow`). **The row's Undo and Redo are
  the SESSION's**: table closed, the step is SAVED at once and the board on screen reads again
  (`AfterDraftChanged`); table open, they are the table's. **Try again on a file changed somewhere else
  opens the table** (its bar offers both versions) - tried again it is refused for ever. The header's
  save failure hides while the table is open; the table's own line says it.
- **"Review changes" on a new board says where it stands and lists nothing** (owner request, 2026-11-03: "the only thing it needs to state is
  'New board - not submitted yet' ... viewing 'a million' changes on a new board is not helpful"; `ReviewChangesWindow.InitializeNewBoard`):
  "New board - not submitted yet", or once `SentReceiptsOf` has a send that still stands (`SubmissionReceiptPresenter.StillStands`, the rule "Board: Name" keeps its name by - it reached a maintainer and nobody decided against it), that it is submitted and not published,
  or once one is in the stable data, that it is published (`NewBoardStanding`, asked first: a board reads as new here until this machine has downloaded it, code review, 2026-11-04).
  Nothing here holds a copy of what was sent to compare with, so changes are listed once it is published. The Submit dialog's "Your
  changes" is as it was.
- **"Review changes" and "Undo changes to [U8]"** (`ReviewChangesWindow`; CRT.Data's `DraftChangeSummary`,
  read by `DraftChangeSummaryReader` - the session's content, else the board file, against the published
  board file with both file lists): one group per component, plus "The board". Each COMPONENT group
  has a red "Undo changes to [U8]" (`ComponentRevert`: every row of the label, all regions, back as
  published - a relabel back to its old label, an added component removed) as ONE step
  (`DraftEdits.UndoComponentChangesAsync`), which the row's Undo takes back; the board's group has none.
  **A file of the component replaced under its own name is a change, and goes back too** (code review,
  2026-10-26; `ComponentRevert.ReplacedFiles` against both lists - the pane reads the draft's from
  `DraftSession.ListedFiles`, never the file): put back by the draft's file list after the rows
  (`DraftEdits.PutBackPublishedFilesAsync` -> `RemoveFiles`), a write the row's Undo does not take back.
  Rows already as published are no step (`ComponentRevert.RowsToPublished`). **The highlights go back
  under the draft's names for their schematics** - an image the draft renamed keeps its new name
  (`SubmissionRowsBoard.FollowSchematics`; code review, 2026-10-26: under the published name they were
  refused at Submit, fixable nowhere in the table), and the rename alone is no change of the component.
  **The Submit dialog shows the same summary** ("Your changes") and **Discard draft lists what is lost**
  (`AsLines(max: 12)`) - the words are `DraftChangeSummary`'s, nowhere else.
- **Unfinished work is saved** (the plan: "Only Submit asks for problems to be fixed"): a category
  emptied, an image row with neither file nor note, a picture CRT cannot show are left to the checks. One exception holds a row back in the pane instead: a scope baseline without its pin, a
  setting and a screenshot (else it is a picture). A row of the board's files, links, credits or
  important signals with a field it needs empty goes in, an error (`BoardRowRequired`, above - held back
  too until 2026-11-01). A file goes in its kind's usual folder (`ContributionFileLocations.DefaultFolderFor`, through
  `ComponentPaneFileNames`). **A save not made takes its copied files back** (`DraftPickedFiles` - a
  file a copy replaced is set aside in `.crt-set-aside` and put back; code review, 2026-10-26): left
  lying in the draft folder, the next write by ANY editor took them in after "could not be saved". A
  file replaced under the name its row cites changes no row, so the draft is written anyway
  (`DraftSession.SaveAsync(evenUnchanged)`).
- **A NEW DRAFT IS SEEDED FROM THE PUBLISHED FILE AS IT IS ON DISK** (`DraftSeeder.SeedFromPublishedFile`),
  never from `BoardDataReader`'s cache - an Excel edit made while CRT ran would be lost.
- **A draft keeps its BASE** (code review, 2026-10-13): `.crt-base.json` (`DraftBase`) - the published
  board as copied, its calibrations, the copied files' hashes - written at seed and by "Bring my draft
  up to date" (`DraftRebaser` around `DraftRebase`'s three-way merge: rows the contributor left alone
  follow the update, theirs win where both changed, conflicts listed). Without it a stale draft sent
  the update's rows back as removals. **"I have looked at this" (`MarkDriftSeen`) never moves
  `BaseRevision`** - the server is told it. Drift is judged by CONTENT (`DraftDriftCheck`,
  `DraftMarker.BaseContentHash`), revisions being dates - and "I have looked at this" records the
  published content it was said to (`DriftSeenContentHash`). **The marker is noted as up to date only
  once the new base is kept** (`DraftRebaseOutcome.NotNoted` otherwise): a marker ahead of its base
  made every later run "already up to date". Bringing up to date also removes untouched copies of files
  the merged board no longer cites, and follows the update's own renames (`FollowUpdateRenames`). Files named `.crt-*` are bookkeeping
  (`DraftFolderLayout.IsDraftOnlyFile`). Files and calibrations count for Submit (`DraftOtherChanges`,
  measured against the base) - and row ORDER since 2026-10-30 (`BoardRowOrder`, against the published
  board, as rows are counted).
- **Every editor changes the ONE draft held in memory** (CRT 4.0 step 1, 2026-10-25; `DraftEdits`):
  the component pane, the label editor, the KiCad calibration and "KiCad data" hand their
  change to the draft's `DraftSession` and save it at once. **Only handing over what the table holds
  and applying the result run on the UI thread** (code review, 2026-10-25): the session is opened,
  the file asked about (`FileChangedOutside`) and the edit worked out with what follows it
  (`DraftSession.Prepare`) on the pool, then applied (`ApplyPrepared` - worked out again when the
  draft moved meanwhile). **A save that cannot be made is taken back out** (`DraftSession.TakeBack`,
  by the rebase's three-way merge when the table pushed a change after it - the later change stays,
  and no undo brings the taken-back one back) and the editor says why
  (`DraftSaveWording.EditNotSaved`) - an explicit save either happens or changes nothing. A transform
  returning the board it was handed is no step at all. Before any
  change the table hands over what it holds (`ChangeComing`), so the change lands on top and one save
  writes both; **nothing holds another editor's save back** - the `SavingElsewhere` notices and
  `TabDrafts.SavingBlockedFor` are gone. Each change is ONE named step of the draft's history
  (`DraftStepWording`), so the table's Ctrl+Z takes it back. A write that is MORE than the content -
  "Bring my draft up to date", Remove of a KiCad file - goes through `DraftEdits.WriteFileDirectlyAsync`
  (held changes collected on the UI thread, saved first, the file read back; bringing up to date
  clears the history, measured against the old base); a KiCad import takes its files in with
  `TakeInNewFilesAsync`. "KiCad data" settles what the table, the pane and the draft hold before it
  opens (`SettleTableEditsAsync`, while they are all still open, so Cancel leaves them as they were -
  the panel's move from a window dropped it, code review 2026-11-01), so a change that cannot be saved
  is asked about once, not behind every click.
- **Each draft's row counts problems too** (`DraftStatusReader.CountProblemsCached`), and the list is
  read again when the tab is shown or CRT's window is activated - when an Excel edit arrives. **Read after every save, so
  it reads each board file ONCE a refresh** (`DraftStatusReader.OnePass`, around the rows' reading only) **and keeps each
  draft's file lookup from one check to the next** (`DiskFileLookup.ForgetWhatTheListMoved` - only a name its board file
  now lists with other bytes is looked for again; 2026-11-16, performance walkthrough: thousands of stat calls and three
  or four parses of the draft just written, on the UI thread, at every autosave). A file taken away by hand is seen by a
  new lookup - the table opening, Submit.
  **That read keeps every unchanged row** (`TabDrafts.KeepUnchangedRows` - `InPlaceList.KeepUnchanged` -
  and `DraftListItem.ShowsTheSameAs`)
  - never Clear and rebuild: a click INTO CRT activates it between the press and the release, and a
  rebuilt row threw the pressed button away ("I need to click it twice", 2026-10-10).
- **Retiring a published draft** (`PublishedDraftRetirer`, CRT.Data's `DraftRetirement`): a draft whose
  work reached the STABLE source is deleted (BETA alone is not enough - a push-back can undo it), after
  every launch status check and when "My submissions" closes; never one holding a change not saved
  yet (`TabDrafts.HasUnsavedTableEditsFor`, `DraftManager.HasUnsavedChanges`). **Nor one made after the
  board's deciding submission was sent** - it holds none of that work (code review, 2026-11-02;
  `DraftRetirement.WasMadeAfter`; a marker or receipt with no time is judged by what the draft holds).
  **What holds a draft is one question, `TabDrafts.IsDraftInUse`** - anything open or opening on it, a
  change not saved, a step to redo - and a later check retires it; `MainRetirePublishedDraftsTests` drives
  the whole step with the test-server gate passed in. **Every file a draft lists must be the published
  board's, name and checksum**: bytes in the tree's store say nothing of this board. A keep caused by
  bytes on their way to the tree's store is not remembered (the store is in neither stamp).
  **A receipt names its board by ID; the drafts flow is keyed by WORKBOOK path** -
  `DraftStatusReader.ResolveForBoard` maps one to the other. A new board's draft is retired once its
  published board is on the machine. A user on the BETA source is told once, when their work reaches
  stable, to switch back (`Main.SourceSwitchNotice.cs`). **A pre-release retires against the test
  instance's stable data too** (owner decision, 2026-11-14: "Retire on test server too" - from 2026-10-25
  it kept every such draft as the work's only lasting copy, and a draft fully published there stayed on
  screen as "0 rows changed"; the Submit dialog's test-server note no longer says the draft is kept).

#### The board table editor (`Controls/BoardTable/`, shown by the Contribute and Maintainer tabs)

"Table" shows the shown board's draft as editable sheets on the right of the Contribute tab, the left column picking the sheet
(`TabDrafts.Table.cs` owns table mode, `TabDrafts.Entries.cs` what shows; `BoardTableEditor` the control; `UnsavedTableEditsWindow` the prompt; colours in
`BoardTableColors.axaml`). Colours are the owner's: green added, orange the changed CELL (published
value in its tooltip), red + strike-through deleted, shown where the row used to be.

- **The Contribute tab's left column picks what it shows** (`SheetsPickedElsewhere`, `ShowSheetPart`, `BoardTableEditor.SheetParts.cs`;
  owner request, 2026-11-03): no sheet tabs there. **The Maintainer tab's tabs are the same entries, under the same names and headings** (owner request,
  2026-11-05: "group and order into what is logical for the new setup"; CRT.Data's `BoardTableTabs`, `ContributeEntriesTests` holding the two together):
  Board - "Schematic images", "Files", "Links", "Credits"; KiCad - "Important signals"; Components - "Basics", "Replacement parts", "Pinout", "Pictures",
  "Oscilloscope baseline", "Files", "Links". A heading is a `TabItem` that cannot be picked; KiCad stands after Board there, as a table opens on its first tab and most
  boards have no important signals. **The strip is a LINE PER GROUP, never a paragraph** (owner request, 2026-11-06: "it wraps into next line, which
  makes it hard to overview"; `SheetTabsPanel`, every position `SheetTabsLayout`): Board and KiCad on the first line, Components on its own
  (`BoardTableTabs.StartsLine`), the two line headings in one column so the tabs line up, a long line wrapped under its own tabs. A tab counts its own changes (`BoardTableSheetParts.ChangeCountOf`), a host remembers the part with the sheet, an undo goes to the
  tab and column holding its change, and `BoardTableDocument.Sheets` and the list of problems over the table go in this order, the list naming each by its tab ("Components: Basics", `BoardTableTabs.NameOf`); a workbook keeps `AllSheets`'. With `SheetsPickedElsewhere` no strip is built. **"Component images" is shown in
  two, "Pictures" and "Oscilloscope baseline"** (CRT.Data's `BoardTableSheetParts`): ONE sheet, as the board file and the server keep it; a row is
  a baseline by its pin alone, so a pin typed moves it across once the cursor leaves it; a row with nothing typed shows in either. **A row that can
  still be a baseline also shows among the baselines, where its pin can be typed** (`MayStillBeABaseline`; code review, 2026-11-04 - neither "Pictures" nor the
  pane's page has a pin field, so a pin cleared, or "Insert row" and a label typed, left the row out of reach): worked on there while the table stands
  (`BoardTableRow.StaysWithBaselines`), holding what only a baseline has (15 published rows), or with nothing yet that says picture. A
  picture's part leaves out the columns only a baseline has, so **whatever walks along the columns goes by the columns shown** (`ColumnsShownNow`:
  Tab, `PasteBlock(columnsShown)` - walking the sheet's, a pasted value landed in the hidden Pin and made the picture a baseline), **and its pills, search and
  first problem cell judge only those** (`CellsShown`). Such a part counts as narrowed (`IsNarrowed`): no row moves by its grip, and a paste adds no rows.
- **The control only paints.** Every rule is in CRT.Data (`BoardTableDocument`/`BoardTableSheet`,
  `DraftSession`, `BoardTableClipboard`, `BoardTableHistory`, `BoardTableRowDrag`,
  `BoardTableSearch`, `BoardTableRowFilter`), because the Maintainer tab shows the same table.
- **Pairing is `BoardDataDiffer`'s rule** (`BoardDraftNaturalKeys`; keys case-insensitive, values
  trimmed + ordinal, first row per key wins - **except a component's rectangles on one schematic, which
  all count**: a highlight's key names a component on a schematic, not a rectangle, so every comparison
  lines them up by all their values, each row's place held as `ComparedRow`, a natural key and an
  occurrence number, never one string; their order alone is no change. A key can stand several times in
  a section's lists: `FieldChanges[key]` holds the fields together, and the optional `ChangedRows` says
  what moved on each, only when a key repeats. A rectangle that only followed its schematic, renamed or
  removed, is the board's change: no group, no undo and no "Draft" mark. A row whose key changed carries
  `BoardRowChange.PreviousNaturalKey`, and both labels get the mark (code review, 2026-11-02;
  `BoardDraftNaturalKeys.MayRepeat`, `BoardDataDiffer.LineUpRepeatedRows`, `ReviewSummary` too)), so the tabs' counts equal the draft row's "N rows
  changed". **A key edit with nothing else changed is ONE row modified** (`BoardDataDiffer.PairRenamedRows`,
  owner decision 2026-10-04 - used by the table, the differ and the server's `ReviewSummary`); a key
  AND another cell changed is an add plus a deleted ghost. **Past `BoardDataDiffer.MostPairsLookedAt` (a million removed x added
  rows of the same other cells) nothing is paired** - the rows read as removed and added (code review, 2026-12-07, Security: the
  server paired an anonymous submission's 100,000 crafted rows at every opening); below it each row's cells are read once and the
  pairs found row by row (`PairGroup`), the same answer as sorting every candidate (`BoardDataDifferTests` holds the two to one).
  **The server's summary compares a note with formatting as the differ does** (`ReviewField.IsNote`), and a declared rename takes
  a row once. **A component's identity is its label
  PLUS its region**; **an important signal's is its display name PLUS its KiCad net**.
- **In the Contribute tab the table is a view of the draft held in memory** (CRT 4.0 step 1, 2026-10-25;
  `BoardTableEditor.DraftSession.cs`, the plan: "What goes away: every Save button in drafts, the
  'unsaved table edits' prompts ... and the table's file watch with its Excel bar"). It works on the
  draft's `DraftSession` from `DraftManager.Sessions` (kept for the run - a draft discarded or retired
  takes its own, `DraftManager.DiscardDraft`). **Every settled change is pushed into the session as
  ONE step** (`BoardTableDocument.TakeSessionEdit` - null, so no step, when no row changed) carrying
  where it was (`BoardTableHistory.Latest`, `BoardTableSessionEdit`); never while a cell is typed in or
  a row dragged. **Only the sheets changed since the last push are built, put in and compared** (code
  review, 2026-10-26 - all nine, three times over, on the UI thread at every edit): every change a sheet
  makes calls `BoardTableDocument.MarkDirty(sheet)`, and a sheet not named there is left as the session
  has it, its very rows - a new kind of change MUST call it too. **The session saves itself** a second after a change, off the UI thread (the save
  timer, `DraftSession.IsSaveDueNow`); where "Save changes" was the table says nothing while all is well and
  "Could not save - <reason>" with Try again (`DraftSaveWording`). **Undo and redo are the session's**,
  and the table is BUILT AGAIN from it after each (`ShowSessionContent`) - so row and cell objects do
  not survive an undo; look them up again. **A file changed outside the table** is read again when CRT
  wrote it (`ReadDraftFileAgain`, an undoable step) and caught by any save after it: `ChangedOnDiskBar`
  offers "Use the saved version" (undoable) or "Keep the table's version" (`Save(overwrite)`) - nothing
  thrown away unasked. **New components stay where they were typed** while the table is open and are
  saved into their category (`BuildRows`), said once. **What goes with a change is said once made**
  (`BoardTableSessionWording.WentWith` - the save-time "Remove schematic image?" question is gone).
  The Maintainer tab's tables are documents (`Open`) and keep their explicit Save.
- **The unsaved-edits prompt has wordings** (`UnsavedTableEditsPrompt`): LeavingSubmission and
  LeavingBoard (the Maintainer tab - Save/Discard/Cancel), LeavingUpdateRequired, DraftChangedOnDisk and
  DraftNotWritten (a draft's table whose save just failed - Discard/Cancel, no Save). A draft's table
  asks only after its save failed: closing it, submitting, managing files and quitting save first
  (`TabDrafts.SaveTableNowAsync`).
- **The grid is ProDataGrid** (MIT fork of Avalonia's DataGrid; theme included as
  `avares://Avalonia.Controls.DataGrid/Themes/Fluent.v2.xaml`). Traps, each found the hard way:
  - Cell colours come from a per-column `CellTheme` whose `Background` BINDS to the cell's state -
    never set a cell's colour in code (containers are recycled).
  - Data columns set `IsReadOnly = false` explicitly, or the grid makes them read-only.
  - `EditTriggers` is set explicitly (double-click, typing, F2) - the default edits on a single click.
  - `CanUserDeleteRows="False"` - the Delete key removed rows behind the model's back.
  - `FilteringModel.OwnsViewFilter = false` - otherwise the grid wipes the view's filter on every
    re-attach. The user's PICK (`FilterWanted`) is kept apart from the filter applied.
  - A value the TEMPLATE sets outranks a plain style: style it through a class trigger
    (`HeaderStyled`, `RowsDraggable`, `SeveralSelected`, `CellsWrap`).
  - Style selectors match exact types: cell text is `BoardTableCellText` (a TextBlock subclass), so
    use `:is(TextBlock)`.
  - A heading's template keeps a 32px column for sort/filter icons the table never shows - the name's
    presenter spans it (`Grid.ColumnSpan`, through the `HeaderStyled` trigger). Headings wrap, the
    heading row sizes itself (no `ColumnHeaderHeight`), and a fit to a heading measures the NAME
    (`ColumnAutoFitGeometry.HeadingWidth`: the space before it repeated after it).
  - The table must never sit inside a ScrollViewer (it would realise every row) - the Contribute
    tab's `WorkspaceGrid` holds the table and the start panel as siblings in a `*` cell, and
    `ApplyTableMode` only switches which is visible. A Grid's `RowDefinitions` are never replaced
    (assigning new ones drew the open row at zero height).
  - Every key the table's markup names must resolve in CRT's App.axaml (`SharedTableColourKeysTests`);
    a missing `DynamicResource` draws nothing, silently.
- **The table owns the keyboard while open**: the component filter backs off on the whole Contribute
  tab (`Main.ShouldReturnFocusToComponentSearch`), and `TabDrafts.FocusTableIfOpen` puts focus in the grid.
  Tab/Shift+Tab move along and wrap (tunnel route); Enter moves down. Buttons hand focus back to the
  grid (`ThenFocusGrid`) - a disabled focused button drops focus to nothing.
- **The grid's view has no filter** (code review, 2026-11-02): a filtered `DataGridCollectionView` removes
  and re-adds the row at every row commit, leaving no current cell and no selection, so what was typed
  next landed on another row. The grid shows `thisShownRows`, which is `sheet.Rows` less what the pills
  and the search hide. A pick or a search replaces it with one Reset; anything else changes it row by
  row, never under a row being edited. `FilteringModel.OwnsViewFilter = false` stays, or the grid's model
  would put a filter back. **The row the cursor is on stays shown until the cursor leaves it**
  (`BoardTableRowFilter.RowsShown`), so a pill can read 0 with one row showing; a row with no cursor still
  drops out, and a pick or a new search keeps nothing. The cursor counts only on a data cell. A click raises
  no `CurrentCellChanged`, and `SelectedCellsChanged` comes before the cursor has moved, so the update is
  posted and reads the cursor afterwards. **Under a pill, many rows changing as one are gone over once, as they end**
  (`BoardTableSheet.RowsTogether`, `RowsChangedTogether`; code review, 2026-11-03) - a new change of many rows says it is one.
  **Neither undo nor redo runs with a row held by its grip**
  (`BoardTableEditor.Undo`; `BoardTableHistory.Apply` returns null while a group is open). **The checks see
  the highlights as the board will hold them** (`HighlightsAsSaved`, against the rows they were last
  followed to: a session follows at each hand-over, a document at Save).
- **Undo/redo (Ctrl+Z / Ctrl+Y)**: a draft's are its session's (above); a document's live in the model
  (`BoardTableHistory`): each step is a snapshot of one sheet's live rows taken just before the change,
  back to the last save. **A new kind of change records `History.Record` before it mutates** - a
  document's undo needs it, and a draft's step takes where the change was from it. Inside a cell being
  edited, Ctrl+Z is the text box's. Undoing back to the saved state clears "unsaved".
- **Rows move by the editor's own drag** (`BoardTableEditor.RowDrag.cs`; ProDataGrid's row drag is
  off): the row moves LIVE with a dashed placeholder, the target read off a FROZEN layout
  (`CaptureRowSlots`) - hit-testing the live grid made the row run away near the bottom edge. A red
  ghost is never a target; a whole drag is one undo step. Alt+Up/Down remain; no move buttons.
- **The colour key IS the filter**: five pills - Added, Modified, Deleted, Errors, Warnings - each a
  toggle; picked ones show rows of any picked kind, and **count the WHOLE DRAFT** (owner decision).
  A pick also hides the tabs of sheets it shows nothing of (`SheetsShown`/`SheetToShow`), and on the Contribute tab
  turns those entries of the left column off. Moving rows
  is off while anything is picked. Three looks: counting nothing (outlined, 0.4 opacity, not
  pickable), counting rows (filled), picked (2px outline). A sheet tab says its name and change count
  only.
- **The checks are in the table** (`BoardDataChecks`, one rule set with the server): **an error in the
  table is a refusal at submit** (`Every_error_the_table_finds_is_one_the_server_refuses`); a new local
  rule is a warning. A problem cell gets a corner triangle drawn as ONE background brush; a problem in
  no row is a line above the table. Duplicates are WARNINGS (owner decision 2026-10-03), marked on every
  row of the set; a save drops no row since 2026-11-01 (an important signal missing a half was the one,
  a warning; `BoardTableRowState.Incomplete` went with it, `BoardWorkbookSchemaTests` holding that no
  mapper drops a row with any text in it) - a field a row needs is an error (`BoardRowRequired`). Submit on a draft with errors sends nothing and goes to
  the first of them in the view picked (above). One warning is the table's alone (the Everything scope, never the server's;
  2026-10-25, since unfinished work is saved): `image.not_displayable`.
- **The search box** (`BoardTableSearch`, the Workbooks tab's `WorklogSearchQuery` grammar, every
  cell): decided ONCE when typed; a search finding nothing anywhere keeps only the current sheet with
  `NothingFoundLine`. **The marks are the table's own, NOT ProDataGrid's**: every data column is a
  `BoardTableTextColumn`, whose cells show `BoardTableCellText` - the row's text bound to `CellText`,
  the search handed down once from the grid (`Marks`, inherited). ProDataGrid's search text block built
  its runs from the previous row's result in a recycled cell, so a narrowed search showed rows with
  ANOTHER row's text (2026-10-09). Do not go back to the grid's search model.
- **Several rows deleted in one go** (`BoardTableEditor.Selection.cs`, `SelectionMode="Extended"`):
  "Delete row" calls `BoardTableSheet.DeleteRows` - one undo step, and a component's rows on other
  sheets go with it (`BoardTableDocument.DeleteRowsOfComponent`; highlights at save). A RENAME keeps
  them. `SelectCell` makes its cell the whole selection. ONE "Insert row" button.
- **Blocks are copied and pasted, with find & replace** (CRT 4.0, 2026-10-25 - step 0
  of the plan, so the table does what Excel was used for; `BoardTableEditor.BlockEdits.cs`, the rules
  `BoardTableSheet.PasteBlock`/`PasteIntoCells` and `BoardTableDocument.ReplaceAll`, the
  words `BoardTableEditWording`). **No fill down** (owner request, 2026-11-07: "I do not understand what
  "Fill down" does ... please remove this functionality entirely" - button, Ctrl+D and its rule gone). Ctrl+C copies the selected cells as a spreadsheet block
  (`BoardTableClipboard.ForCells`). Ctrl+V lands a block from the selection's top-left cell down the
  rows SHOWN - red rows passed over, rows added at the end unless a pill or search narrows the table,
  columns past the last and a pasted heading row left out, each said on the status line; ONE value
  onto several selected cells fills them all. Ctrl+H / "Replace": capitals ignored, the
  rows shown on this sheet - of a sheet in two the part shown, its rows and columns - **and of those columns the ones
  ticked under "Columns"** (owner request, 2026-11-07: "restrict replacement to specific columns"; a drop-down with a tick
  per column shown, "Every column" and "Unselect all" (owner request, 2026-11-07: "so I can choose only one column"),
  kept per sheet and part by column NAME while CRT runs -
  `BoardTableEditor.ColumnsTickedFor`): "Find" shows and marks only what is in them (`BoardTableSearch.Literal`'s
  `columnsOf`, `Searches`; a cell knows its column - `BoardTableCellText.ColumnIndex`), and the count and "Replace all" go by
  them. **A tick changed keeps the table on its sheet and part, whatever they then show** (code review, 2026-11-08:
  "Unselect all" moved it to another sheet holding the text, the list then ticking that sheet's columns), and the list open
  as another is shown is made again for it. **Home and End go to the row's first and last DATA column, Ctrl with them to the first and last row shown**
  (`MoveToRowEnd`; owner report, 2026-11-07): the grid's own Home went to the marker column, no cell of the board, and left
  the table scrolled. **"Find" starts with what the search box
  filtered by, the cursor after it, nothing selected** (owner request, 2026-11-07) - trimmed, as the search read it, **and the
  bar opens ON THE SHEET SHOWN** (owner report, 2026-11-08: "Replace" on "Schematic images" searched for "128" went to "Board:
  Files" - columns unticked there earlier, or a space after the word, left "Find" nothing on it; `OpenReplaceBar`, and the
  posted `TextChanged` of the text it opened with is no new search). **Its "Find" IS the
  table's search while the bar is open, as typed** (owner request, 2026-11-07: "only search for the string
  as-is and do not 'AND' multiple words or exclude with minus"; `WorklogSearchQuery.Literal`,
  `BoardTableSearch.Literal`, the cells split by `BoardTableReplaceText`): it narrows and marks the rows as
  the search does, the words in "Replace with" drawn in place of each match in a color of their own
  (`BoardTable_ReplacePreview_*`), "Replace all" counting the places in a badge
  (`BoardTableDocument.CountReplacements`, the very cells `ReplaceAll` changes), the search box empty and
  greyed out until "Cancel" (no "On every sheet" any more). Ctrl+F: the search box. **Each is ONE undo step**
  (`BoardTableSheet.AsOneChange`, a history group ended whatever happens - left open, every later
  edit joined it); a read-only table offers none of them, copying aside.
- **Row order is what the user sees, and new components are PLACED** (`ComponentPlacement`: a new
  component goes into its category in natural label order, a new category last, an edited one stays
  put; a regional twin straight after its twin). **Order is NOT a change `BoardDataDiffer` counts** -
  it is counted beside it, by `BoardRowOrder` (owner decision, 2026-10-30: order is a change - see
  "ORDER IS A CHANGE" above); the table colours no row that only moved.
- **Hover cards** (`BoardTableEditor.FilePreview.cs`): pointing at a FILE cell opens a card at once -
  a `Popup` in the window's overlay layer, light dismiss OFF, beside the cell. Every text tooltip is
  instant (`CellToolTipDelay`) and NOT hit-testable, so the pointer reaches the cell below. The bytes
  come from the host's `IBoardTableFileSource`. **A changed COLOR cell shows both colors in the same card** (owner request,
  2026-11-01: "a popup showing the colors 'Changed from' and 'Changed to'"; `BoardTableEditor.ColourChange.cs`, the rule
  `BoardTableColourCells`): a swatch and its text per side, "(not set)" for a blank one - no bytes needed, so with or without a source.
- **Every cell wraps; a double-click on a heading's edge fits the column to every row**
  (`BoardTableEditor.TextWrap.cs`, `ColumnAutoFitGeometry`; the grid's own fit measured only built rows). **No column starts narrower
  than its heading, the space before the name repeated after it** (owner report, 2026-11-11: 0px between a short column's heading and its
  edge; `FitColumnsToHeadings`, a least width set once the headings are laid out - and dropped back to `LeastColumnWidth` as the header row
  is pressed, so a drag can still make it narrower).
- **Every row is as tall as its cells ON SCREEN, the first row too** (owner report, 2026-11-11: the first row twice as tall as
  the same rows under it): ProDataGrid hides the cells of columns scrolled out of view, so they count for no row's height -
  except at index 0, whose every cell it shows (`DataGridCellsPresenter.MeasureOverride`, "|| OwningRow.Index == 0": it sizes
  columns by that row). `BoardTableEditor.FirstRow.cs` holds that row's off-screen cells to a plain row's height after each
  layout. Scrolled to a long note, every row grows; scrolled back, they all shrink.
- **Several selected cells: a veil and a 1px blue edge on each** (`BoardTable_Selection_Fill`, `..._Edge`; owner report,
  2026-11-07: the "Board label" cells "miss some dividers" - the veil is as light as the grey grid line, which vanished
  into it), never on the current cell, which keeps its frame.
- **The current cell has no fill and a 2px dashed red frame** (the template's `CurrencyVisual`
  restyled; the grid's focus visual, selection outline and fill handle hidden).
- No "Restore row"/"Revert cell" buttons (owner request, once undo existed); the model keeps them for
  the Maintainer tab.

#### Workbooks (`Tabs/Workbooks/`) and the worklog

**The tab reads "Workbooks"** - "My Devices" from 2026-11-06 (owner request, a try) to 2026-11-08 (owner request: "When we
can have cases where there might never be created any devices, then its most significant meaning of this tab is about
workbooks"; the Configuration tab too) - and only what shows devices says devices: the "My devices" list, the device form,
the bar's "Device" drop-down. The scope's choices name both lists, the workbooks first ("Show all workbooks and devices").

**WITH NO DEVICE MADE, THE WORKBOOK LIST STANDS IN MAIN'S LEFT PANEL IN PLACE OF "My devices" (below)** (owner request, 2026-11-08: "when there are no devices
created, then the list of workbooks should move into the left-side panel, as there are no devices to display there. This
would make the content area larger for the actual worklogs"; `TabWorkbooks.PlaceWorkbookList`, called at every device
refresh): the tab's `WorkbookListArea` - its own card styles included - goes into `DeviceListHost` in place of
`DeviceListArea`, looking as that does there (`WorkbookListHeading`, "Workbooks" with its count badge, over a framed list,
"Clear" under it; the tab's "N workbooks" line hidden), and the tab's list column and splitter shut (width 0, the saved width
untouched and put back - `ApplySplitterWidths` leaves the column alone meanwhile). The first device made puts both back.
`MainDeviceListTests.With_no_device_the_workbooks_stand_in_the_left_panel_and_the_first_device_puts_them_back`.

**WHILE THE TAB IS SHOWN, ITS "My devices" STANDS IN MAIN'S LEFT PANEL, THE WORKBOOKS IN THE TAB** (owner requests,
2026-11-06: "when in the 'My Devices' tab, I want the 'My devices' list and the 'Workbooks' list to show in the left-side
panel, where the component category and component list is", then "I have changed my mind in terms of moving the
'Workbooks' to the left-side panel - please again have them visible where they were previously, but do keep the 'My
devices' in the left-side panel"; `Main.DeviceList.cs`, `TabWorkbooks.ShowDevicesIn`): Main takes the tab's
`DeviceListArea` - its heading over its framed list - once, at construction, into `DeviceListHost` (the line under it,
`DeviceListSeparator`, hidden); the
category and component lists (`ComponentListsGrid` - their container, hidden whole, as the Contribute tab switches the
lists in it) and the buttons under them (`ComponentActionsPanel`) give way while the tab is shown, Hardware and Board stay.
**The list stays the tab's**: its controls in the tab's name scope (a test's `tab.GetControl` finds them, and a tab built on
its own keeps it above its workbooks), filled by the tab's code. **Its card styles go with it** -
`TabWorkbooksCardStyles.axaml`, included by the tab AND by the list's border: a style of the tab no longer reaches a control
standing outside it. **No "Add device" beside it** (owner request: "no need for it") - the worklog bar's. **Its heading
stands over the frame as "Hardware" and "Board" stand over theirs, not bold** (owner request, 2026-11-06: "make it a
headline for the panel below"), **how many it lists in an outlined badge after it** (owner request, 2026-11-07;
`DeviceCountHost`), **and "Clear" stands UNDER the frame, outside it, in line with the workbook list's "Clear"** (owner
requests, 2026-11-06: "should always be visible even if scrolling down in list", and 2026-11-07: "outside of the 'My
devices' panel ... vertically align the two buttons"; `ClearDeviceButton`, greyed out with nothing picked; the two the same
height above the window's foot). **A card is up to three lines** (owner requests, 2026-11-06 and 2026-11-07; `BuildDeviceCard`):
the name and status; the serial number or unique identifier with how many workbooks the device has at that line's end - **a
device with none has no blank line**, its count moving up beside the status; its hardware and board, **its condition in stars
at that line's end** (none for 0). **THE ORDER IS "Sorting of devices"** (owner request, 2026-11-07; the Configuration tab's
radio buttons under the scope, `UserSettings.DeviceSorting` - `deviceSorting`, "Name" by default - every rule
`OwnedDeviceSorting`): by name (`NaturalLabelComparer`), by hardware, board and name, or BY HAND - each card a drag handle
at its right edge (`DeviceListCard`, an `IDraggableRow` that is its own container, `ListRowDrag`), the order stored on the
devices themselves (`OwnedDeviceRecord.DisplayOrder`, `OwnedDeviceStore.SetOrder`; a new device goes last, one never placed
after the placed ones by id). The bar's "Device" drop-down lists them in the same order (`TabWorkbooks.SortDevices`).
**"Find a previous repair" searches the devices too** ("so it also covers devices and not only workbooks/worklogs";
`WorklogSearchIndex.ForDevice` - the card's name, serial and board, and everything typed on the device), the list narrowed to
what it finds and the match marked on the three lines (`OwnedDeviceWording.NoDevicesMatch` with none).
**WHAT BOTH LISTS SHOW IS ONE SCOPE** (owner request, 2026-11-06: "This should now follow devices and not workbooks" -
"Show all devices", "Show only devices for selected hardware" in the middle, "Show only devices for selected board"; asked,
"Follow the same scope" for the workbooks; `MyDevicesScope`): every device and workbook, those of any board of the
hardware shown, or those of the board shown - the default. Stored as the workbooks' scope always was (`workbooksScope`,
`UserSettings.WorkbooksScope`), "CurrentHardware" its new value, which CRT 3.x - reading the same file - takes as the board
shown. With devices but none in the scope the list says so (`OwnedDeviceWording.NoDevicesInScope`). Every device is still
read for a device's page and the lookups; only the cards follow the scope.

`TabWorkbooks.axaml(.cs)`, `.BoardPreviews.cs` (the board pane), `.Summary.cs` (the summary strip),
`.Export.cs` (PDF/ZIP), `.PreviewReorder.cs`, `.Devices.cs` (the user's devices). A workbook is a
repair on one board; it holds worklogs.

- **`WorklogManager.ResolveActiveWorkbook(workbooks, savedActiveId)` is the ONE place "which workbook"
  is decided** - saved id if still on this board, else the newest. Activation goes through
  `Main.ActivateWorkbook` (`UserSettings.ActiveWorkbookIdByBoard`, persisted per board) via a settable
  action, so tests drive the real path. `SelectWorkbook` has deliberately no "already selected" guard.
- **Every worklog change funnels through `Main.RefreshWorklogBar`**, which refreshes the bar, this tab
  and the Schematics overlay (`SetShowWorklogEntriesList` when the shown workbook changed,
  `RefreshWorklogEntriesListForCurrentWorkbook` otherwise - the second branch was missing once, and
  edits did not redraw). It runs AFTER `_currentBoardData` is assigned on a board change.
- **"Show marked area" ON anchors a pill to its area; OFF parks it in the image's top-right corner**,
  identically on the Schematics view, its thumbnails and this tab's board pane - all three use
  `ParkedBadgeGeometry.ArrangeInTopRightBlock`. A fourth surface must too. Ticking it on an entry with
  no area gives a real, draggable square in the BOTTOM-right (`WorklogDefaultAreaGeometry`); an
  existing area is never moved.
- **Pills and cards open the SAME editor** (`OpenEntryEditor`), with the component checklist from the
  shared `WorklogEntryScope.BuildComponentsInScope` and the Schematics tab's own highlight-rect cache.
- **Status pills and category chips have exactly TWO looks**: SELECTABLE (only in the editor; the
  chosen one filled) and INFORMATIONAL (everywhere else) - every informational one comes from
  `Handlers/Theme/WorklogInfoPillBuilder.cs` (1px border in its own colour). Do not draw one by hand.
  A counted pill drops its icon. A "#N" badge's fill is the CATEGORY colour and its padlock the STATE
  colour.
- **The board pane's schematic images are `SchematicPreviewPictures`'** (2026-11-16, performance walkthrough - each
  was decoded full size on the UI thread, three or four times a board switch): decoded off the UI thread at most
  `SchematicPreviewPictures.Width` wide, their own size from the header (the worklog editor maps areas by it -
  `Initialize(..., schematicPixelSize)`), kept by path and stamp, and **never disposed by the tab or the editor** - a
  picture still drawn takes the render thread down. Detach only clears the pane. **The tab's cards and pane are built
  only while it is SHOWN** (`TabWorkbooks.IsShown`; Main calls `RefreshWorkbooksIfShown`/`RefreshBoardPreviewsIfShown`),
  its attach building them; a test of the tab's cards shows the tab first. The Overview and Resources tabs too wait to
  be shown (`TabOverview.BuildRowsWhenShown`, `Main.ShowResourcesWanted`).
- **Storage: one folder per workbook (`workbook_{id}/`), one per worklog inside it (`worklog_{id}/`),
  each holding its own `index.json`.** **A deleted id is never handed out again** - workbook ids (the
  root's own `index.json`) and worklog ids (`WorkbookRecord.LastWorklogId`) - because ids name
  exported files and attachment folders. The
  allocators also skip ids already on disk. **No migration** of old data.
- **A NEW entry is held in memory until Save** (`thisIsDraftEntry`); Save re-allocates the id
  (`AddEntryRecord`) and moves the draft's attachments; Cancel and the title-bar close delete a
  draft's attachments. An existing entry's sub-list changes save at once (`PersistEntrySilently`).
  **Moved or deleted are ONLY the files the draft's own rows name** (`MoveEntryAttachmentsFolder(..., names)`,
  `WorklogManager.DiscardDraftAttachments`; code review, 2026-12-07): two new worklogs open at once reserve one number and
  share its folder, and the second, moved on or cancelled, carried away or deleted the first's photos - and its record.
  **Nothing else writes into a worklog an editor holds** (`WorklogEntryEditorWindow.IsOpenOn`): the editor writes back its
  copy whole, so a collection attached meanwhile lost its photos - "Attach collection to worklog" refuses it then.
- **The search** (`WorklogSearchQuery` in CRT.Data, `WorklogSearchIndex`): words ANDed, quotes, -minus,
  case-insensitive substring; text fields only (no numbers, no Open/Closed). The matched ids are
  computed once per refresh and shared by list, pane and entry list. Typing is debounced 200 ms;
  `RefreshWorkbooks` re-reads the box itself. Which workbook the TAB shows follows the filter; which is
  ACTIVE does not.
- **Both splitters persist their width**, wired with `AddHandler(..., handledEventsToo: true)` -
  `GridSplitter` marks its release handled.
- **Export** (`WorkbookExportModel` decides what goes in, tested; `WorkbookPdfExporter` paints, layout
  untested): two buttons, the extension from the button (`EnsureFileExtension` REPLACES the other
  format's); files named `Workbook_{id}_{Hardware}_{Board}_{YYYYMMDD}`, never the title; attachments
  under `worklog_{id}` (`WorklogManager.BuildEntryAttachmentsFolderName`, the one definition).
  QuestPDF traps: **`ZipArchive` in Create mode cannot `GetEntry`** (it crashed CRT - `WriteZip` tracks
  names itself); **there is no percentage unit** (placement is proportional via
  `ExportOverlayGeometry` and aspect ratios); **a zero-sized container holding text fails the whole
  document** (three guards); **the icon font is read on the UI thread** (`EnsureIconFontLoaded`); a link
  row needs a scheme or PDF readers ignore it (`BuildLinkTarget`); image sizes come from the PNG/JPEG
  header (`TryReadImageSize` - which JPEG markers carry a size is the subtlety); areas are CLIPPED to the
  image. The export is not opened afterwards (`ExternalTargetLauncher` would refuse its path).
- **Links in user-typed text are clickable** (`TextLinkFinder` in CRT.Data decides - only `http://`,
  `https://`, `www.`; `Handlers/Theme/TextLinkRenderer.cs` renders), merged with search highlighting in
  one pass. Templated rows use the `TextLinkRenderer.LinkText` attached property INSTEAD of `Text`.
  Titles are not linkified.
- **An oscilloscope collection's captures can be filed into a worklog** ("Attach collection to worklog" in
  its window, below; the component info window's "Attach image to worklog" on its saved-image banner did it
  for one capture until 2026-12-06 - owner request: only the virtual oscilloscope captures since, and the
  popup's saved screen went with it): ONE modal (`WorklogAttachCaptureWindow`, the collection's alone, no
  comment box), entries ranked by `WorklogAttachTargets` (component match first, then ascending id), the
  bands named by disabled `ComboBoxItem` headers (preselection by VALUE). "Create new worklog" opens the
  full editor with the photos attached (`AttachCapturedPhoto` after `InitializeForNewEntry`), filed
  against the CURRENT schematic, parked. It and the editor's Photos share `WorklogAttachmentWriter` (id
  allocation skipping existing bytes, rollback on a failed persist, the entry re-read from disk).
- **The user's own devices** (CRT 4.0 step 4, 2026-10-28 - the plan: "Your own machines, each with its
  repairs"; owner decision 2026-10-24: "Device" wherever a person reads it, `OwnedDevice` in code -
  minipro's "device" is the chip type; `OwnedDeviceStore`, `TabWorkbooks.Devices.cs`). **Stored like
  workbooks**: one `device_{id}/` folder each in the Workbooks folder (its index.json and photos), ids
  from the root index.json's `lastDeviceId` - BESIDE `lastWorkbookId`, one file, so each allocation
  keeps the other's (`WorklogManager.AllocateNextDeviceId`) - never handed out again, **nor an id a
  workbook still names** (a lost counter brought a deleted device's id back, its repairs on the new
  device); a field a later CRT writes is kept by the device, the workbook record and the root file
  (`JsonExtensionData`). **A repair names its device** (`WorkbookRecord.OwnedDeviceId`, null for none,
  `WorklogManager.SetWorkbookDevice`), never a list on the device: a deleted workbook leaves nothing
  behind, and an id no device has reads as none (`OwnedDeviceRepairs.DeviceOf`).
  "My devices" lists the devices of the scope (above), each card saying how many workbooks it has (owner request,
  2026-11-06: "Just as in the 'Device' drop-down list"; `BuildCountPill`, on its second line); the card marked is THE DEVICE
  PICKED (below), and a card clicked picks it and opens its PAGE in place of the workbook: what it is (status as words,
  `OwnedDeviceStatus`, its pill `WorklogInfoPillBuilder.BuildDeviceStatusPill` - the tab's one informational look - its
  condition in stars, `ConditionStars`), its
  repairs on ANY board - headed "Workbooks associated to this device" (owner request, 2026-11-06), the history export too - totalled
  by ONE `WorkbookSummary` over every worklog, time and cost by the workbook headline's own `BuildTimeAndCostStats`
  (`OwnedDeviceRepairs.Summarize`/`HeadlineStats`), then a headline per part (owner request, 2026-11-06: '"Photos" should
  sit just above the photos'): its links of interest and comments (a link clicked opened through `ExternalTargetLauncher`),
  and its photos, EACH IN A PANEL OF ITS OWN WITH ITS COMMENT UNDER IT ("I want each photo to have its own panel and with its
  text displayed below"), a photo clicked opened in the worklog's viewer. **THE PAGE ONLY SHOWS** (owner request, 2026-11-07:
  "it should not allow for direct edits or 'Add X', as this should be a view-only place"): everything is changed through
  "Edit device" - no notes box, no "Add photos", no "New repair" - **and a part with nothing in it has no headline**
  ("Only show headlines if it has data"; `DeviceLinksSection`, `DeviceCommentsSection`, `DevicePhotosSection`); with no
  workbook it says so (`OwnedDeviceWording.NoRepairsYet`). **The device's NOTES ARE GONE, the description is the one text**
  ("Remove the 'Notes' as we now have the 'Description'"): notes an earlier pre-release stored are read into the end of the
  description (`OwnedDeviceStore.FoldNotes`, `notes` written no more - `Notes` null, `WhenWritingNull`), so nothing typed is
  lost. **No "Changes made to it" any more** (owner request,
  2026-11-06: "this is exactly what the workbooks will cover") - deleted with its recording and its part of the export; a
  `changes` array an earlier build wrote stays in the device's index.json untouched (`JsonExtensionData`). **Its
  description is several lines** (Enter a new line, Ctrl+Enter saves) and keeps them on the page and in the export -
  "Where it came from" until 2026-11-06 (owner request: 'change text "Where did it come from" to "Description"'), STORED
  as `origin` still, its property `Description`. **The form's Region shows only for a board with regions**
  (`BoardRegions.Has`, the board read as viewed off the UI thread; a region stored on a board without them is kept, not
  shown). **"Unknown" is the first status and the first region, "Not mine any more" no status** (owner request, 2026-11-06:
  "this is different data as I see it"; "Not set" the region's none until then): a new device's status is "Unknown", a
  blank one reads so, and "Not mine any more" an earlier pre-release stored stays as any word this CRT does not know.
  **Its condition is 0 to 5 stars** (owner request, 2026-11-06; `condition`, `OwnedDeviceCondition` - a star clicked sets
  that many, the one set clicked again none, the stars lit up to the one under the pointer; the export says it in words, a PDF
  font having no star). **The stars are SHAPES, never a font's glyph** (owner request: 'have this show prettier ... more
  "depth" and coloring'; `ConditionStarGeometry`, `ConditionStars`): a lit one gold, light at its top and deeper at its foot,
  a darker edge and a soft shadow; an unlit one a quiet outline - colors `Workbooks_Star_*` in both themes.
  **Its links of interest are a worklog's** (owner request, 2026-11-06: 'the same "Links of interest" for the device';
  `links`, `OwnedDeviceStore.AddLink`/`UpdateLink`/`RemoveLink`, the worklog's `WorklogAddLinkWindow` and `WorklogLinkRow`),
  saved as the comments are, and in the exported history (`ComposeLinkRows`, the worklog export's own).
  **Its photos are dragged into another order** (owner request: "rearrange the photos, just like it is possible to do in the
  worklogs"; `ListRowDrag` over the form's ONE `ObservableCollection` of `WorklogAttachmentRow`s - an `IDraggableRow` since -
  the order `OwnedDeviceStore.SetPhotoOrder`, at once on a device). **A device with workbooks keeps its hardware and board**
  (owner decision, asked: "Locked while it has workbooks" - "I should only be allowed to associate that workbook to a device of
  the same hardware/board"): "Edit device" greys the two boxes out and says why (`OwnedDeviceWording.BoardLocked`), and
  `OwnedDeviceStore.Update` takes no board for such a device whatever it is handed. "Associate workbook to device" offers the
  devices of the workbook's board alone (`OwnedDeviceRepairs.ChoicesFor`); a workbook already on a device of another board -
  from before - keeps showing it until changed.
  **THE DEVICE FORM IS LAID OUT AS THE WORKLOG'S EDITOR** (owner request, 2026-11-06: "more like the 'Worklog' modal, where
  it has these same possibilities ... Comments - Photos"; `OwnedDeviceWindow`): fields and comments left, photos right,
  the worklog's own small windows (`WorklogAddCommentWindow`, `WorklogAddPhotoWindow`) and rows (`WorklogCommentRow`,
  `WorklogAttachmentRow`). **An existing device's comments and photos are saved as they change** (owner decision, asked:
  "At once, as a worklog does"; `OwnedDeviceStore.AddComment`/`UpdateComment`/`RemoveComment`, `AddPhotos` with a comment
  each, `UpdatePhoto`) - Cancel takes back the fields alone, and `ChangedOnDisk` has the page drawn again; a new device's
  are held by the form and written with it (`Create(details, comments)`, then its photos copied in - one that could not be
  is said on its page). **A photo clicked - the
  worklog editor's, the form's, the page's - opens `WorklogPhotoViewerWindow`, which ZOOMS** (owner request, 2026-11-06:
  "zoom in/out with scrollwheel"; `PhotoZoomView`: the wheel at the pointer, a drag to move, a double-click whole, every
  position `PicturePreviewGeometry`'s, the source rectangle in the photo's pixels). **"Add device"** - the worklog bar's -
  adds one on any board, no workbook needed, and PICKS it; with none, the list's line names that button (2026-11-06: the
  owner had not found it). **The worklog bar has "Add device"
  too, its last button, after "Add worklog" and "Add workbook"** ("Create new workbook" until 2026-11-06; owner requests that
  day: with no device and no workbook the bar offered only that, and "show the 'Add device' as the last button";
  `Main.AddDeviceFromBarAsync` - the tab's own `AddDeviceAsync`, the device picked, then the tab shown on its page). **The device form
  opens over CRT's window whichever tab is shown** (`TabWorkbooks.DeviceFormOwner`; owner report, 2026-11-06: "clicking the
  'Add device' in the top-bar result in nothing"): a tab not shown is out of the window's visual tree, so
  `TopLevel.GetTopLevel` of it is null - a form a tab opens for a caller elsewhere asks for `MainWindow` then.
  **Photos are copied in, and a device deleted, off the UI thread under
  the BusyOverlay**, each under a PLAIN name directly in the device's folder
  (`ComponentPaneFileNames.ForDevicePhoto` and a containment check - Security, code review 2026-10-28: on
  Linux a "\" in a picked name took the copy out of the folder), what could not be added said
  (`OwnedDeviceWording.PhotosAdded`); each photo decoded small ONCE (kept by path, length and write
  time), every workbook read once per refresh - handed over by `Main.RefreshWorklogBar`, which has read
  them - and the board pane not rebuilt behind the page (`ShouldRebuildBoardPreviews`). Enter in "Add
  device" saves from a box, never from a focused button. An action on the page
  reads the devices AGAIN before drawing it (`ShowDeviceAgain` - drawn from the old list, a change
  added did not show). "Add workbook" ALWAYS asks the device when creating (the plan:
  "one of yours on this board, a new one, or none"): "None" and the devices with the board, and an
  "Add device" BUTTON beside them - never an item of the list (code review, 2026-10-29: reaching "A new
  device" with the Down key opened the dialog) - whose form keeps THIS board (`boardFixed`) and picks
  what it adds; one on another board is not offered. Its title follows the device picked ("New repair
  on <name>"). **A device added there is on disk even when the form is then cancelled**: the form is
  opened ONLY through `Main.ShowCreateWorkbookAsync` (the bar's "Add workbook"), which shows it whatever the form closes with (`AfterCreateWorkbookForm`) - no caller to
  forget it. Under a workbook's title "Associate workbook to device" ("On my device" until 2026-11-06, the
  form's too - owner request) puts it on a device with its
  board, or the one it is on. "Delete device" asks, and its repairs stay. Words: `OwnedDeviceWording`.
  **THE WORKLOG BAR IS TWO DROP-DOWNS, "Device" THEN "Workbook", AND ITS BUTTONS** (owner requests, 2026-11-06: "a device
  selector as the first drop-down, and then it will show all workbooks for this device in the other 'Workbook' selector",
  "a badge shown as the last in each line", "remove the highlighted text in the top-bar" - the workbook's counts and dates
  and its Open pill beside the picker went - and "Create new workbook" was cut off at the window's edge; slice 4c's picker
  stood above Hardware until then). The buttons are docked right and always whole. **The drop-downs are as wide as the line
  each shows** (owner request: "have the two drop-downs resize, so it will show as much as the text in the drop-downs as
  possible" - fixed shares until then; `BarPickersPanel`, the rule `BarPickersGeometry`): short of room, shared as water
  fills - a short line stays whole beside a long one cut short - and clipped to their place on a narrow window.
  **Each line ends in its badge** - a device's status (`BuildDeviceStatusPill`), a workbook's Open or Closed
  (`BuildStatePill`) - in the open list and the closed box alike, **and the badge gives way before the words do**
  (`BarPickerLinePanel`, the rule `BarPickerLineGeometry`: the closed device box read "Working" and not "C64" at 1100px).
  **With "Show workbooks for all devices" picked, a workbook's line STARTS with its device's name in a badge** (owner
  request, 2026-11-07: "It should not show this when I have selected a specific device"; `Main.DeviceBadgeOnBar`,
  `WorklogInfoPillBuilder.BuildDeviceNamePill`), none for a workbook on no device; short of room it takes at most
  `BarPickerLineGeometry.LeadingShare` of the line, the words before the badges at the end.
  **THE DEVICE DROP-DOWN IS THE DEVICE PICKED, REMEMBERED** (owner request: "rename 'No device' to 'Show workbooks for all devices'
  and then have that as first selection. When this is selected (and it is per default if never set before) then it will
  show all workbooks"; `UserSettings.WorklogBarDeviceId`, null for all): its lines are `BarDeviceChoice`s, "Show workbooks
  for all devices" first, then every device, **each with how many workbooks it holds, an outlined badge last on the line,
  after the status** ("a counter for number of workbooks", then "I actually did mean an outlined badge, and please show
  that as the last, right of the status"; `WorklogInfoPillBuilder.BuildCountPill`). **A drop-down with nothing ever made for it is not there, its label with it**
  (owner request, 2026-11-08: "if no devices or workbooks exists yet ... then its drop-down boxes should not show either";
  greyed out until then; `FillBarPickers`) - the device one with no device, the workbook one with no workbook on any board -
  and the other has the room. All devices lists EVERY workbook, a device its
  own (`OwnedDeviceRepairs.Of`), on any board. **IT IS ONE CHOICE WITH THE DEVICE MARKED IN "My devices"** (owner request,
  2026-11-06: a device selected there "will only show the workbooks for this device in the 2 workbooks lists", and a
  workbook selected there "I want that device selected in both the drop-down and in the 'My devices' panel"): a card clicked
  picks it (`TabWorkbooks.SelectDevice` -> `Main.PickDevice`; the device picked clicked again only shows its page - a workbook
  of it clicked since is kept, never swapped for the repair a pick works on), a workbook card clicked picks the device it is on - or all
  devices for one on none (`TabWorkbooks.SelectWorkbook`) - and "Clear" picks all (`Main.ClearDevicePick`); the tab's list
  is then the device's workbooks, on any board, a card naming its board only when it is not the one shown. **WHILE A DEVICE
  IS PICKED CRT WORKS ONLY IN ITS WORKBOOKS** (owner decision, asked: "Only the device's" - the drop-down went back to all
  devices until then, never hiding the workbook "Add worklog" wrote into): the active workbook is resolved among them
  (`OwnedDeviceRepairs.WorkedIn`, in `RefreshWorklogBar` and `Main.ResolveActiveWorkbookForBoard` - "Add worklog" and the
  popup's capture alike), so with none of them on the board shown there is none: the workbook drop-down says so
  (`OwnedDeviceWording.NoWorkbookOfDeviceYet`/`NoWorkbookOfDeviceOnBoard`) and "Add worklog" is hidden - never another
  device's workbook written into unseen. **The pick is checked FIRST in `RefreshWorklogBar`** (`OwnedDeviceRepairs.BarFilter`,
  saved back): a device gone is all devices, and so is another board shown that is neither its own nor holds one of its
  workbooks (a device whose board CRT cannot show stays - there is nowhere to go); with the worklog off nothing is read and
  the pick is kept. **With NO board shown the pick is kept too** (owner report, 2026-11-06: another device clicked "does the
  exact same thing as 'Clear'"): switching HARDWARE replaces the boards' list before the board is picked, the bar is drawn in
  that moment, and a device on its way to its own board on another hardware was let go of - `MainDeviceListTests` holds it
  through the real drop-downs. **A workbook activated off the device picked takes the pick along** (`Main.ActivateWorkbook`/
  `ActivateWorkbookAcrossBoards` -> `FollowWorkbookInDevicePick`, the rule `OwnedDeviceRepairs.PickFollowing`): its own
  device, or all for one on none - a workbook "Add workbook" made on another device is the one worked in; **and so does the
  workbook shown, put on another device or none under its title** (`TabWorkbooks.PutShownWorkbookOnDevice`; code review,
  2026-11-08: it dropped out of both lists, another workbook worked in). The workbook
  drop-down says "Select a workbook" in its place with none on the board shown and all devices picked; with no workbook
  at all it is not there (above). **A device picked** works on the repair `OwnedDeviceRepairs.RepairToWorkOn` names (newest OPEN,
  any board; else newest on its board now - only on a board CRT can show, `Main.CanShowBoard`), its board selected first,
  and is remembered; **one with no repair to work on has its own board shown (`SwitchToBoard`, a board CRT lists) and its
  page opened on the "Workbooks" tab** (owner request: "it should not open the 'create new workbook' modal, but instead it
  should go to the 'My Devices' tab and select that device"), and stays picked. All devices picked changes no workbook.
  **"Clear" under the tab's workbook list leaves NO WORKBOOK WORKED IN on the board** (owner request, 2026-11-06: 'a similar
  button named "Clear" ... that will clear the selection of the workbook'; asked, "No workbook worked in"; `ClearWorkbookButton`,
  `Main.ClearWorkbookPick`): `WorklogManager.NoWorkbookChosen` (0 - ids start at 1) saved as the board's active workbook, which
  `ResolveActiveWorkbook` reads as none - no card marked, the bar's drop-down "No workbook picked" (`Main.NoWorkbookPickedText`),
  "Add worklog" hidden - till a workbook is clicked, picked, activated or made. CRT 3.x, reading the same settings, finds no
  workbook 0 and takes its newest. In its place the device picked's page, or "No workbook selected".
  **A board key becomes a drop-down selection only through `Main.FindListedEntryForBoardKey`** - a
  board the drop-downs LIST, not unticked in the Configuration tab's list (code review, 2026-10-29:
  selecting a hidden one blanked them, the bar's own workbook picker too) - and a device's board
  switched to must be the one SELECTED afterwards, or no repair is started (it went on the board still
  shown). **A pick is made from the OPEN list**: closed, the arrow keys and the wheel do nothing (each
  step was a board load, and a dialog could open mid-scroll); the device already shown chosen again
  (an item clicked, Enter or Space) is a pick too - no selection change says so
  (`OnDevicePickerPropertyChanged`). **The click is counted on the TUNNEL route**: the ComboBox closes
  its list in its own bubble handler, so a bubble handler saw it closed and never counted a click
  (second review, 2026-10-29). A selection change is the pick, never also the close after it. A pick
  whose board switch lands nowhere (the board in other capitals) draws the bar again on the workbook it
  works in.
  A pick and the forms it opens use what the last `RefreshWorklogBar` read (`thisWorkbooksLastRead`,
  `thisDevicesLastRead`), never a second read of every folder. The bar's workbook picker reads "#3 | No video", one on
  another board than the one shown "#3 | No video (C64/250407)" (`Main.WorkbookPickerText` - the device is the picker beside
  it), and its "Add workbook" preselects the device picked, else the bar's workbook's, when it has the board shown. `RefreshWorklogBar` reads the devices ONCE (none with
  the worklog off) for the drop-downs and the Workbooks tab.
  **"Export history"** (slice 4d, `TabWorkbooks.DeviceHistory.cs`; content `DeviceHistoryExportModel`,
  drawing `WorkbookPdfExporter.History.cs`): two buttons on the device's page, PDF or ZIP, as a
  workbook's export. The device heads every page; first what it is, the summary of every repair
  (`OwnedDeviceRepairs.HeadlineStats` over the workbook's own panel), the list of repairs, its changes
  and photos; then every repair OLDEST FIRST, from a fresh page, drawn by the workbook export's own
  `ComposeHeader`/`ComposeContent` - never a second drawing of a repair. **Each repair is on ITS
  board's pictures**: the board shown's as CRT holds them, any other's read from its board file as
  viewed (`DraftBoardSource` + `BoardDataReader.LoadAsync`, off the UI thread - never
  `DataManager.LoadBoardDataAsync`, whose statics Main reads after its own load). The ZIP: the PDF,
  "device photos/", and each repair's files under "workbook_<id>/worklog_<id>/".
- **A board's pictures are found by ONE rule, `BoardPicturePaths`** (the Schematics tab's thumbnails,
  the Workbooks tab's board pane, a workbook's export, a device's history): in CRT 4.0 a picture row
  NAMES a file of its board, its bytes stored under their checksum (`DraftFileResolver`), else an
  Excel-era path under the data root. The Workbooks tab joined the name to the data root by itself
  until 2026-10-29 - on 4.0 data its pane showed no board and every export went out without one.
  **The Workbooks tab takes Main's map for the board it LOADED** (`Main.CurrentBoardPicturePaths`,
  `LoadedBoardPictures`): worked out FIRST in the load's pool pass (`BoardPicturePaths.Place` - each
  picture resolved once, the thumbnails taken from the same list; guarded, so a later failure in that
  pass cannot take the tab's pictures with it), handed over BEFORE the thumbnails decode (the pane
  redrawn with it, with the worklog on), cleared as a load begins, and answering only for the board
  it was made for (`PathsFor`). Worked out again from the drop-downs at draw time, a refresh between a
  board change and its load resolved the old board's names against the new board's file. Null while
  not worked out: the pane says "Finding the board's pictures...", and worklogs whose pictures none
  could be drawn are SAID, never a blank pane. **Both exports take a board's pictures one way**
  (`TabWorkbooks.PicturesOfBoardAsync`): Main's map for the board shown once there, else read from the
  board's file as viewed (`DraftBoardSource.ResolveViewed` - board file, draft folder and new-board
  from ONE resolution; `BoardFileListings.ReadDocument` - rows and file list from ONE read). Both open
  one save dialog (`TabWorkbooks.PickExportPathAsync`).

#### Oscilloscope collections (`Handlers/Collections/`, `Main/Collections/`, the popup's `ComponentInfoWindow.Collections.cs`)

**Captures taken in the component info window, shared as a page for a forum's help** (owner requests, 2026-11-25: "a
possibility for a user to capture one or more oscilloscope images and make that a "collection". Then that collection can
be shared to the internet on various forums like Lemon64, Forum64 or Reddit"; the plan's step 2, 2026-11-26, comments
on each image step 3 and the website's "Your collections" step 4, the same day - the accounts, the comments and that list
went again on 2026-11-28; decisions in the memory note).
Every rule both ends keep is CRT.Data's (`CollectionRules` - id, "Delete in" 1 day / 1 week / 1 month / 1 year (default; owner
request, 2026-11-28 - "6 months" kept by an earlier CRT reads as the year), never past a year ahead, limits, the page's anchors;
`CollectionPng`; `CollectionContract`'s records), CRT
asking before it sends and the server again (`CollectionFlows`, server 14.1.0). **A collection is kept at most a YEAR,
COUNTED FROM EVERY SHARE** (owner decision, 2026-11-27: "The max years a collection can be shared is 1 year, and not 5
years - however, every time the user shares it again, it resets its time"; `CollectionSharing.DeleteAtFor`, server
16.0.0): "Share" is always offered while it holds a capture, and sends the date anew; a "5y" an earlier CRT kept reads as
the year. **A PAGE GOES ONCE THE DAY IT NAMES HAS ENDED, NEVER DURING IT** (owner request, 2026-11-29: "if the deletion date says
2026-Nov-20, then it should be deleted at earliest at 2026-Nov-21 (e.g. 2026-Nov-21 00:00 or alike)"; server 18.1.0):
`CollectionRules.DeleteAt` is the MIDNIGHT AFTER the last day, UTC - the day's of a share and the choice - the server keeps every
date sent so (`AtTheEndOfItsDay`, and migration 0033 moved the live ones), and **every date a person reads of a page to come is its
LAST DAY, `DeleteDateText`, never `DateText` of the moment** - the window, the list, the page's badge, "All collections". A deletion
that happened (`DeletedUtc`) is said as it happened.

- **ANYBODY SHARES, NO ACCOUNT: A PAGE IS OWNED BY THE KEY KEPT WITH ITS COLLECTION ON THIS COMPUTER** (owner decision,
  2026-11-28: asked who may share once accounts were no longer for everybody, "Anybody, no account"; server 17.0.0, migration
  0031): `LocalCollection.OwnerKey` - CRT.Data's `CollectionRules.NewOwnerKey`, 64 lower-case hex characters, `IsOwnerKey` -
  made and KEPT before the first share is sent (`CollectionWindow.WithOwnerKey`), so a first share whose answer was lost is
  sent again under the same key and the server changes the page it made; every request carries it
  (`CollectionRoutes.OwnerKeyHeader`, `X-CRT-Collection-Key`), the server keeping its SHA-256 alone and answering "not found"
  for another key's collection (`CollectionFlows.OwnerHashOf`, `IsOwnedBy`). **So only this computer changes or deletes the
  page, and the window SAYS SO** (owner request, the same day: "It must also be clear that the collection is then tied to the
  computer, and reinstalling CRT on another computer will not give access to the online collections";
  `CollectionWindow.ThisComputerOnly`, `NotSharedYet`, `FirstSharedLine`) - nothing promises a reinstall on the same
  computer keeps it either. **`IsShared` asks for the key too**: a collection shared with an account before 2026-11-28 reads
  as not shared, and "Share" makes its key and a NEW page - its old page, which no key owns, goes at its date or by the
  administrator's delete - while it is up the window, the list and "Delete collection" say so (`LocalCollection.PageNoKeyOwns`,
  moved to `EarlierPage*` as "Share" makes the key, so a share that fails still says it), never "on this computer only". **A key
  and no page is a share never answered** - said as such ("its page may be on the server"), the key kept; a key made for a share
  that left nothing on the server (`CollectionClient.Result.NothingKeptUnderKey`) is let go of again, and `ForgetPage` lets go of
  the key with the page. **A 404 is "gone" only in the service's own words** (a proxy's HTML 404 says nothing of the page). The
  limits are the server's per INTERNET CONNECTION (an IPv4 address, an IPv6 /56 - a household; `CollectionFlows.ConnectionOf`, the
  models keep their /64; the routes' and pages' requests an hour too), 20 new collections and 1,000 captures (100 MiB) a day
  (`CollectionRules`), **and EVERYBODY'S TOGETHER, 500 new collections and 1 GiB of newly STORED pictures a day, each picture once
  whatever keys send it** (`CollectionFlows.MaximumNewCollectionsPerDayFromEverybody`; code review, 2026-11-28, Security: an IPv6
  /56 is 256 connections, and filled the room for a year within the hour) - **holding back only a connection past its fair share
  of the day** (`FairShareCollectionsPerDay`, `FairShareBytesPerDay`: any budget everybody shares can be used up, and must never
  block the hobbyist); a picture sent again counts by its FIRST upload (`first_uploaded_utc`, never `uploaded_utc`, which moves
  for the sweep). **At most 16 bodies are read at once (64 MB), 2 from one connection** - captures and collections' words alike, the
  flow deciding before a byte is read (`CollectionUploadGate`, `CollectionFlows.ReceiveImageAsync`/`ReceiveContentAsync`; anybody
  makes a key, so it guards no memory), at 4 KiB a second at least and within 5 minutes. **The connection is kept a day, then
  forgotten** (the hourly sweep's `ForgetConnectionsAsync`) - never at a delete, which must still count against its day. **"All
  collections" comes in pages** (`CollectionListFlows.PerPage`, `?page=`).

- **A collection is ONE BOARD'S and stays on this computer until "Share"** (`CollectionStore`: a folder per collection
  under `AppConfig.CollectionsFolder`, its captures by checksum - a test hands it a folder of its own, never the
  user's). The popup's "Collect captures into" row - shown once an oscilloscope session has been seen, its button "Manage
  collection" ("Show collection" until 2026-11-30 - owner request) and "Capture into collection" on the SAME line since 2026-12-06
  (owner request: "having then only one line for this") - picks one PER
  BOARD (`UserSettings.CollectionOfBoard`, "...ByBoard" so a renamed board takes it along), and every capture of the virtual
  oscilloscope "Capture into collection" opens goes into it (below), with the settings READ BACK from the oscilloscope and the
  baseline shown - and **the component AS THE POPUP
  SHOWS IT** (`CollectionCaptures.ComponentOf`: its title, category line, description, purpose and pins with net and
  reading, and since 2026-11-29 its replacement parts, files by checksum and links, and WHERE EACH PIN IS on the drawing -
  `PinoutAreasForCollection`, as parts of it, from `PinoutDrawing.PinAreas`/`PartPictureDrawing.PinAreas`) **and a picture of its
  pinout drawing** (`ComponentInfoWindow.PinoutPictureForCollection` - the popup's ON-SCREEN drawing pictured, as a control drawn
  off screen finds no theme resources; kept by checksum beside the captures, `CollectionStore.AddCapture(..., pinout)`). **It is
  drawn at 96 DPI into a picture twice its size, under a scale of its own, the ground filled first in the same context
  (`DrawVisual`) - NEVER a `RenderTargetBitmap` above 96 DPI** (owner report, 2026-11-29: the page showed its top left part, the
  pins and names larger than the case): Avalonia 12.2.0's Skia context there reads back its transform WITH the DPI scale once a
  clip or opacity is popped (`DrawingContextImpl.Transform`: `_currentTransform` null after a Restore) and applies the scale
  again to the next transform pushed - so everything drawn after the first pop came out at 4x. The headless tests draw nothing;
  the render harness's `--pinout-picture` draws real pixels - **and**
  the oscilloscope it was taken with** (`LocalCapture.Oscilloscope`, the "Oscilloscope" tab's vendor and model while a session is
  open - `TabOscilloscope.ConnectedOscilloscopeName`, `CollectionCaptures.OscilloscopeNameOf`: "Rigol | DS2202A", a "|" between
  brand and model since 2026-11-29 so the page bolds each; sent once each as the request's
  `Oscilloscopes`, server 16.1.0, migration 0030; owner request, 2026-11-28), all taken before anything is awaited
  (`CollectionCaptures`; the very same screen is one capture, said so, and a screen `CollectionPng` refuses is said at the
  capture - `CaptureAdded`). Main hands each popup a `CollectionContext`
  (`Main.Collections.cs`). **The pin, signal name and expected reading are a BASELINE'S** shown as the capture is taken - a
  picture shown (its "Pinout", say) gives none (2026-11-29: the owner's captures over "Pinout" read "U21 - Pinout") - **and the
  pin is typed in the collection window** (owner request, 2026-11-29: "make that pin number editable in the collection";
  `CollectionCaptures.WithPin`: its signal and reading follow from the component's pins as captured, else none), **as is a
  headline of the capture's own** ("For each image, then do have an editable headline"; `LocalCapture.Headline`, one line,
  `CollectionRules.MaximumHeadlineLength`, sent as `CollectionImageEntry.Headline`, server 18.1.0, migration 0033).
- **A CAPTURE OF A COLLECTION IS AN IMAGE OR A DEEP CAPTURE** (owner request, 2026-12-03: "give the user a possibility to do an image capture
  or a "deep capture""; server 21.1.0, migration 0036). **BOTH ARE TAKEN IN THE VIRTUAL OSCILLOSCOPE SINCE 2026-12-06, NEVER IN THE POPUP**
  (owner requests: "I do no longer want this window to control the oscilloscope with the keyboard - only the "virtual osciloscope" should be
  able to control the scope. Note that the "Synchronize oscilloscope" should still work as-is", "Remove the two options for "Capture as" ...
  as I want to move this into the virtual oscilloscope", "Clicking "Capture into collection" should call the "virtual oscilloscope""; asked:
  the image shown's one pin, captured as often as wanted, and "Capture as" only there): **"Capture into collection"**, at the end of the
  "Collect captures into" line (`ComponentInfoWindow.CaptureButtons.cs`), pressable while the oscilloscope has a session, a collection is
  picked and an image is shown - why not in its tooltip - opens `BaselineCaptureWindow` FOR A COLLECTION (`CollectionCaptureHost`, an
  `IBaselineCaptureHost`): its page never shown, the virtual oscilloscope alone, over the popup, on the image shown's pin; NO baseline beside
  the screen and no pins to go round (`IsForCollection`), "Captured into the collection" over a capture, "Set view as thumbnail" for a deep
  one (`CollectionStore.ReplacePicture`); its "Capture as" remembered in `UserSettings.CollectionDeepCapture`. Every capture is added to the
  collection at once under the virtual oscilloscope's `BusyOverlay`, the same screen twice said and added once. **It never sets the
  oscilloscope for its pin** (`SetScopeFor` - the popup's "Synchronize oscilloscope" did, and the person fine-tunes from there). The popup
  closes it with itself, another component or the same label on another board (`CloseCollectionCapture`; a popup never closed as it
  lost the front - `CloseOnDeactivate`, never set, went with its handler on 2026-12-07); the same image and collection pressed again brings the one open to the front. **The popup has no
  oscilloscope keys** - "Numpad controls oscilloscope", its "Learn more", the screen saved to the image folder with its banner, "Attach
  image to worklog" and "Take out of the collection" went (`UserSettings.componentInfoKeyboardHandling` stays written as found, for CRT
  3.x); its digits always pick a pin.
  **It keeps its PICTURE, drawn from the recording (`RecordingPicture.PngOf`), as every capture has one, and the recording beside it**
  (`LocalCapture.RecordingSha256`, `RecordingView`; `CollectionStore.AddCapture(..., recording)`, the bytes `<sha256>.crtrec`) - so the thumbnail,
  a forum's preview, the ZIP and "Attach collection to worklog" are the picture's. A thumbnail clicked replays it (`CollectionReplayWindow`,
  one for all; its "Set view as thumbnail" draws the picture ANEW, so its checksum changes - the window knows its capture by the RECORDING's,
  and `LocalCapture.PictureOnPage` is the picture its page still shows, which "Delete image" names). **Checked to its last byte on both sides**
  (`CollectionRecording`: written again it must be the very bytes), and **the administrator's delete for good blocks the RECORDING too** - a
  new view is a new picture. **On the page: a "Deep capture" badge, and the capture opened large REPLAYED AT ONCE** (owner request,
  2026-12-06: "the web should not only be a static image showing a one-frame snapshot - it should show the same interactive virtual
  oscilloscope"; asked, "Yes, straight away" - a "Replay" button until then, server 22.0.0): opened by a click, a key, the wheel, a link or
  the page itself, found by the address's id as `:target` is not set while the page is read; "Reading the recording" over its picture
  meanwhile, which stays where the recording cannot be read or there is no script; "Previous image" and "Next image" in the replay's bar,
  which covers the areas that go back and on, and Esc the viewer's
  (`CollectionReplay.js`, a second fixed script, only on a page with one, allowed by its hash, `connect-src 'self'` for the recording -
  a change to it is checked by eye in a browser, as no test runs one: the server's tests hold its hash, its line ends and the numbers it
  shares with CRT.Data). Its readings, triggers and steps are CRT's own, written a second time there - **a change to the recording's format, the
  view's text or how a trigger is found goes into that script in the same change.** **As CRT's virtual oscilloscope since 2026-12-08** (owner
  requests: "drag the trigger level and the 0V position up and down with the mouse", "the +/- buttons ... vertically stacked like in CRT, as
  up/down arrows"): the trigger level's marker - its arrow and its words - and 0V's are dragged, a step at a time as their controls turn
  (`dragMark`, the trace held still meanwhile, its triggers looked for again as it is let go of), and each control is its name and value with
  an arrow up over an arrow down at its right (`.scope-arrows`). **"COPY LINK" UNDER A DEEP CAPTURE BEING REPLAYED COPIES A SHORT LINK TO ITS
  VIEW** (owner request, 2026-12-08: ""Copy link" on an opened deep scan should link directly to the view (zoom level, time, selection etc.)
  ... save that as a short-link for the collection, so the URL does not get cramped"; asked, "Short link on server"; `CollectionViewLinks`,
  migration 0037's `collection_view_links`, server 23.1.0): the script's capture-phase click on `[data-copy]` sends `{recording, view}` to
  `POST /collections/{id}/views` - the view as `RecordingView` writes it, `selectFrom`/`selectTo` after it (`viewTextOf`) - and copies the
  `{link}` answered, "<site>/collections/<id>/v/<code>", in the click's own gesture where a browser takes a promise (`ClipboardItem`); one
  refused copies the capture's own link and says so under the screen. **Anybody reading the page makes one, so what is kept is bounded and
  nothing typed**: read by `RecordingView` and written anew (`Canonical`, at most 400 characters), the same view one code, 500 a collection, 200
  a day per connection and 5,000 from everybody (`CollectionViewLinkGate`, in memory), only of a collection everybody sees and a recording it
  shows, a form from another website refused; the links go with their collection - deleted, swept, reset. `GET .../v/{code}` redirects to
  "?v=<code>#view.<anchor>" (the page alone once the capture is off it), and the replay starts with the view `GET .../views/{code}` answers,
  once - "?v" dropped at the next capture opened (`dropLink`).
- **THE "Oscilloscope" TAB'S "Collections" LISTS THEM ALL, NO OSCILLOSCOPE NEEDED** (owner request, 2026-11-27: "where we now
  have the "debug window" ... can we then have two tabs - one for "Debug" (or name this better if you can) and one for
  "Collections" ... we will show all collections and have a management interface for them"; `TabOscilloscope.Collections.cs`,
  every word CRT.App's `CollectionListing`): the log's place is screen tabs (`ScreenTab`, the "Maintainer" tab's look, its
  `ModeBadge` App.axaml's since; four since 2026-12-05, below), "Communication log" - shown first, a terminal's monospace and green words on the theme's own
  ground in a frame set in from the strip (`Log_Bg`, `Log_Fg`, `Log_Border` in both themes; owner request, 2026-11-29: the black
  box it was "does not match the look of the tabs ... find a "light" version of the "terminal experience"") - and "Collections": a card per collection
  of every board, the newest made first, its first capture, board, captures and where it stands. **Its buttons open the
  collection's window** - "Open collection" (or the picture; "Show collection" until 2026-11-28 - owner request), and "Delete
  collection" opening it ASKING (`Main.OpenCollectionWindowToDelete`, `CollectionWindow.AskToDelete`): the window's delete is
  the only one - it takes the page down under the key, knows a page no key here owns - never a second copy in the list; "Open
  shared page" only while it is shared (`CollectionListItem.IsShared`; offline is not shared). Read again whenever Main says
  the collections changed (`Main.ShowCollectionsAsTheyAre` - the popups' drop-downs and the list, ONE call), as the tab is
  shown and as "Collections" is picked. The store is asked for each time
  (`OscilloscopeCollectionsHost.Store`), as a test sets its own after Main is made. A tour step of 4.1.0 shows the tab.
- **THE "Oscilloscope" TAB'S RIGHT SIDE IS ONE STRIP: "Edit my model" (WHILE OPEN), "Test results", "Communication log",
  "Collections"** (owner requests, 2026-12-05: "When doing an "Edit my model" I want this as its own seperate tab, and not as the
  current weird "appended above tab"", "when I run the "Run full test suite", then I want the same UI look as when running the "Test
  deep capture"", "if there are any errors, I want the problematic fields to highlight in "Edit my model"", "I want it possible to
  clear the log"; asked, "In the strip" and "One "Test results" tab"; `OscilloscopeScreen`, `ShowOutputTab`, `ScreenShown`): the
  editor's tab reads "My scope is not listed" or "Edit my model" as it opens (`OpenModelEditor`), and goes as it closes, the log shown
  if it was. **"Test results" shows the LAST test, "Run full test suite" or "Test deep capture"**, a step a line as it ends - its name,
  what was sent and answered, passed, failed or passed over (`TabOscilloscope.TestResults.cs`, `TestStepRow`); the suite's steps are
  its palettes, each named by its first command's label (`SuiteSteps`, every palette run through `SuiteSteps.RunAsync`, its outcome
  `PaletteOutcome` - `ExecutePaletteAsync` returns it, a command the scope's "Last error" refused failing its step), and after a
  failure the rest is "Not tried". "Copy results" copies them (`DeepCaptureTestWording.ResultsText`). **A failed step's box is framed
  red in the editor, a passed one green** (`thisTestMarks`, per command key, for the model tested: framed only while the editor shows
  that model, red staying red within a run, a box's own "Try it" or change framing it anew - `FrameRow`, `MoveTestMarks` on a rename
  or an own copy made); a drop-down too (`ComboBox.TrialPassed`/`TrialFailed`). "Clear log" empties the log (`ClearLog`, the lines
  waiting to be shown with it). **"Let an AI assistant help"** stands over the editor (owner request, the same day: "make this "AI
  friendly" ... instruct the AI in the best possibile way"): the Wiki page's address, a "Learn more", and "Copy a request for my AI" -
  `ScopeModelAiRequest`, the page as GitHub shows it and as plain text (`AppConfig.WikiPagePlainUrl`), the scope's name and every
  value by the editor's labels in its order, an empty one "(not filled in)", nothing of the person. **The Wiki page's last section,
  "Instructions for AI assistants", is written for the AI** - how to find each value in a programming manual, how sure to say it is,
  how to check it with the person; a value added to the model gets its place there too. `WikiHelpPageNamesTests` holds the panel's
  heading to the page.
- **THE COLLECTIONS ARE KEPT PER SERVICE** (code review, 2026-11-27: a server id is one database's): "Collections" for a
  release, "Collections-test" for a pre-release (`ContributionServer.FileNameFor`; a 4.1.0 pre-release moves the folder it
  used before at `StartAsync` - `CollectionStore.TakesOverEarlierFolder`, never once 4.1.0 is released).
- **The collection window changes its rows IN PLACE** (thumbnails notify; code review, 2026-11-27: each thumbnail rebuilt
  the whole list, and a note being typed lost the keyboard), **writes what the server answered onto the collection AS KEPT
  AFTER THE WAIT** (an edit made meanwhile stays), and runs "Delete image", "Stop sharing" or the delete one at a time under
  its `BusyOverlay` ("Share" says its own progress). **Its words** (owner requests, 2026-11-28): **"Share" reads "Update share"
  while the page is up** (`CollectionWindow.ShareLabel` - offline, "Share" again brings it back), "Delete image" ("Take out"
  until then), "Open shared page" ENABLED only while shared ("Open web page" until then), "Attach collection to worklog", the
  date the page goes BOLD with "Clicking "Update share" will update the deletion day." (`DeleteDateLine`, `BoldRuns`), and no
  "Shared on ..." line - while shared, `SharedStateLine` says the page is this computer's alone. **"Delete image" TAKES A SHARED
  COLLECTION'S CAPTURE OFF ITS PAGE AT ONCE, ITS DELETION DATE UNTOUCHED** (owner request, 2026-11-28: "do not touch the expiry date.
  This date should only change when the USER does something"; `TakeOutAsync`, `CollectionClient.RemoveImageAsync`, `DELETE
  /api/collections/<id>/images/<sha256>`, server 16.1.0): that one capture and nothing else - never "Share", which sends a date -
  under its key, then off this computer; refused, it stays here too. **A collection in step with its page
  stays so** (`DeleteHere`: the hash of what was shared moved to the collection as it now is), and one with a change not shared yet
  keeps saying so. The server keeps the collection's component facts and oscilloscopes as shared - only "Share" rewrites them, so a
  scope only the deleted capture was taken with stays named on the page until then. **Its boxes' words** (owner requests, 2026-11-29): the collection's text "Oscilloscope image
  note" ("What is wrong, and what was tried so far" until then), its links "Internet posts where this collection is shared - one link
  per line" - **and under them "Show these links on the shared page"** (owner request, 2026-11-30: "it should be optional, if the
  user wants this listed or not when sharing"; `LocalCollection.ListPostsOnPage`, true for a collection kept before): unchecked,
  `RequestOf` sends none, the links staying here, and the change reads as one since it was shared. **"Copy shared link" ("Copy link" until 2026-11-29 - owner request: "only enable the button, if the collection is
  shared") is ONE split button by FORMAT, never a button per forum** (owner decision,
  2026-11-28: "OK to your proposal for the forum button"; CRT.Data's `CollectionLinkFormats` - BBCode, Markdown, HTML (owner
  request, the same day: "add an option of "HTML" ... embed the link in "<a href>"" - its words HTML-encoded), a plain link;
  the line after the link names no CRT - owner request, 2026-11-29: ", shared with Classic Repair Toolbox" "sounds like
  advertising"): a click copies in the format picked last, named on it ("Copy shared link (BBCode)"),
  remembered (`UserSettings.CollectionLinkFormat`, `collectionLinkFormat`, handed in as `CollectionWindowHost.LinkFormat`/
  `RememberLinkFormat`); its arrow lists the four, each with where it works. **It opens where it was left, its size too** (`UserSettings.CollectionWindowPlace`, one for every
  collection's window, handed in by `CollectionWindowHost.Place`/`RememberPlace`) - **`KeptWindowPlace`, the ONE way a window keeps
  its place**, which "Capture from oscilloscope pin-by-pin" uses too (`WindowPlace`, `BaselineCaptureWindowPlace` until then) -
  **and Esc closes it**, or, a delete being asked, keeps the collection.
- **Share sends the WHOLE collection; the server answers 409 naming the captures it lacks, which CRT uploads, then sends
  it again** (`CollectionClient`). A collection shows only pictures ITS OWN KEY uploaded. **The collection keeps the
  deletion date it SENT, never the server's echo** (`Result.SentDeleteAtUtc`; 2026-11-26: the database keeps
  milliseconds, so the echo read as "changed since it was shared" at once) - what was sent is a checksum of the request
  (`CollectionSharing.ContentHash`), the window saying "changed since it was shared" only once it differs.
- **The page names nobody** (owner decision) - the board, the id, the dates shared and deleted, each capture with its
  settings and note - built by the server, everything typed encoded, `noindex`; nobody is behind a page but a key, whose hash
  is never shown.
  **CRT's own baseline is NOT shown** (owner request, 2026-11-27: "Do not include the baseline image, as that is not
  relevant"; server 16.0.0, migration 0029 dropped its columns) - so the pages read nothing of the data trees. **In its
  place the component, as the component info window shows it** (owner request, the same day: "show sometihng like the
  component info window ... to get some context for this specific component and pin?", answered "Also the drawn pinout"):
  the collection's `components` (CRT.Data's `CollectionComponent`, ONE per label - the latest capture's, `RequestOf`) and
  each capture's `pinoutSha256` (uploaded and checked as a capture is, and kept while a collection shows it - the sweep and
  `FindShownImageToAsync` ask both columns), opened by **"Component info" under the capture seen large, in a POPUP of its own**
  (owner requests, 2026-11-29: "Maybe have that as another popup?", then "Clicking "Component info" will show the information
  (including the drawn IC) from component info window in a new popup" - beside the picture until then; `CollectionPages.InfoOf`,
  **the browser's own `popover`** - no script, no address of its own, its "x", Esc or a click beside it closing it - **hidden by
  the page's CSS until open**, so a browser with no popover shows nothing of it; kept open from one capture to the next by the
  script; the drawing beside the pins table, the pin captured marked, Net only when any pin has one - **never "Expected
  reading"** (owner request, 2026-11-30: "this might have been measured in a completely different scenario"; server 20.0.0 - CRT
  still sends each pin's reading and it is kept, and `ComponentInfoLengthOf` counts none)). A
  capture taken before CRT kept its component's facts (2026-11-27) has none, so no button. **ITS PINS ARE PICKED AS IN CRT'S
  WINDOW** (owner request, 2026-11-29: "it works alike the application, where I both dynamically can choose a pin from the table or
  the IC view. Also do show the other information in component info window, like files and links"; server 18.3.0): an SVG over
  the picture of a rectangle per pin (`CollectionComponent.PinoutAreas`, thousandths of a 1000 by 1000 `viewBox` stretched over
  it - drawn by attributes, the CSP allowing no style attribute), each area and each row marked by its pin's number (`data-pin`,
  "2 [64K]" being pin 2 - `ComponentVocabulary.PinNumberOf`); the script lights a pin in both as it is pointed at, and a pin of
  this component with a capture of its own opens its first (`CapturesOfPins`) - its area and its row's number links, the whole row
  with the script - the popup kept open on the next capture. Under the pins: replacement parts, **files linked where the server's
  OWN data trees store their bytes** (`CollectionFileLinks` - stable, then BETA, `Files/<ab>/<sha256>.<ext>` at their public
  addresses; one only a draft has is left out, nobody could open it) and links, in the window's order. **The popup is written
  once for EVERY capture of its component** (its picture marks that capture's pin, with no script), **so what it writes is
  BOUNDED** (code-review loop, 2026-11-29, Security: 300 captures of a 300-pin component made a page of some 450 million
  characters at every anonymous view): `CollectionRules.ComponentInfoLengthOf` adds up an upper bound of the popups' HTML over
  the captures, and over `MaximumComponentInfoLength` a collection is refused on both sides (server 19.0.0) - **a new part of
  the popup, or of what a capture writes of its component elsewhere, is counted there**, or `CollectionPagesTests
  .The_bound_on_component_info_is_above_what_the_page_writes` fails. What the popups share is worked out once per page
  (`CollectionPages.ComponentInfoParts`), at most two LARGE pages are put together at once and the anonymous page shared by its
  views a minute, keyed by the collection's `UpdatedUtc` - so whatever changes what the page shows moves it (`CollectionPageBuilds`), a file's place
  in the trees is kept five minutes (`CollectionFileLinks`), a collection's components list at most 300 different files, and
  **a list over its count is said as that alone, every message names its label shortened, and at most 30 problems are said**
  (`CollectionRules.SaidProblems` - a body is 2 MiB, and each of those once made a refusal of a hundred megabytes or more). **A component's places on its drawing go only when every capture of it with a
  pinout picture was measured on the same drawing** (`CollectionSharing.WithAreasEveryPictureHas`) - the page lays them over
  each capture's own picture.
- **THE PAGES LOOK AS THE OWNER'S OSCILLOSCOPE NETWORK CAPTURE GALLERY DID** (owner request, 2026-11-27: "find heavy inspiration
  in my other project ... a nice dark view with nice UI functionalities" - the archived `Z:\mydir\http\!OLD\commodore-repair-toolbox.dk\public_html\onc`;
  `CollectionPages.Css`, server 15.1.0): a dark slate page under a frosted bar (CRT, the red "Will be deleted" badge, "Download N
  captures"), **the board as the page's headline, "Board: <b>hardware</b> | <b>board</b>", the oscilloscope under it,
  "Oscilloscope: <b>Rigol</b> | <b>DS2202A</b>", then the collection's title** (owner requests, 2026-11-28: "the oscilloscope brand
  and model"; 2026-11-29: "have "Board: .." as the first top-line headline (biggest text)", then "below the headline of "Board: ..."
  the add the line with the oscilloscope"; `CollectionPages.BoardHeadline`, `OscilloscopeLine`, server 18.2.0), **and THUMBNAILS
  ONLY on the page itself** (owner requests, 2026-11-28: "it should not show any large images - only the thumbnails"; 2026-11-29:
  "it should not show the larger images below", then "U21 | VIC-II | 8566 / Pin 2 | A14 .. and then the text at the right-side (so
  it has two panels, left and right)"): a card per capture, holding its anchor, under its thumbnail **TWO PANELS - on the left its
  component, each part bold** ("**U53** | **Dynamic RAM** | **4164**" - `TitleOf`, its label alone without its facts; no link since
  2026-11-29 - owner request: "the user can click the thumbnail image"), **and its
  pin, "Pin 2 | A14"** (`PinLineOf`); **on the right its own headline over its note**, five lines at most - each capture's section
  under the grid went on 2026-11-29. Each capture's VIEWER made of CSS alone (`:target`, ids "view.<anchor>" - a "." no anchor
  holds), **its footer AS THE OWNER DREW IT** (2026-11-29, a picture "have this information"): on the left a table of its facts -
  "Component", "Pin" ("**2** | **A14**"), T/DIV, V/DIV, Trigger level - each value bold, what is not known left out (`FactsOf`; never
  "Expected reading" since 2026-11-29 - owner request: "not guaranteed to be true for the reading the user does"); in the middle its own headline and note; on the right "Copy link" and "Download", "Component info" under them - no
  "1 / 4" (not in the drawing). **ONE small fixed script** - the viewer's keys (Left/Up back, Right/Down on, Esc - or, the popup
  open, only the popup's, which the browser closes), its mouse wheel (on, back - **a capture a turn of it**, a touchpad's small steps
  added up; owner request, 2026-11-29: "it should work like scrolling in the component info window" - one every 350 ms until then;
  not over the component's facts, nor with Ctrl, which zooms), "Copy link", keeping "Component info" open from one capture to the
  next, and **a viewer closed leaving the page's own address** (owner request, 2026-11-29: "#viewer.closed ... makes the URL look less
  clean": it still closes it, and the script takes it off again, `history.replaceState`) - allowed by its hash
  (`CollectionPages.Script`/`ScriptHash` in the Content-Security-Policy) - nothing typed ever goes into it, and nothing else may run.
  **The footer of every collection page names no CRT** (owner request, 2026-11-29: "Shared with Classic Repair Toolbox ... Download
  it" - "this is advertising"). **A COLLECTION'S OWN PAGE'S FOOTER IS "REPORT CONTENT", THE OTHER PAGES HAVE NONE** (owner request,
  2026-11-30: 'change this to "If there is something on this page that should not be here, then report it by a click [Report
  content]" - and then it should send an email to me with the link and some text explaining whey I receive the mail'; "Something
  on this page ... Mail <address>" until then - no mail address is on any page now; server 20.0.0): a form, `POST
  /collections/{id}/report`, refused from another website first, no token (anybody may report); only a collection everybody sees
  is reported (`CollectionReports.ReportAsync`, by `FindShownToAsync`), and each administrator is mailed its link, why the mail
  came and the sign-in that returns to the page (`EmailTemplates.CollectionReported`) - nothing of the reader. **`CollectionReportGate`
  holds it back, in memory**: a connection at most 10 reports a day, a page mailed about once a day (later readers are told the
  administrator knows), everybody at most 50 mails a day, and a report no mail could be handed to the outbox for is given back
  (`LetGo`). The reader is answered with a page of its own and a way back (`CollectionPages.Reported`, `NoMoreReports`,
  `ReportNotSent`). **The viewer goes back and on by FOUR LARGE
  AREAS** (owner request, 2026-11-27: "a big part of the right-side ... Same also for up/down", answered "Top and bottom areas
  too"): left and top back, right and bottom on, the side ones showing a light round arrow (dark captures hid a dark one), each
  titled "Previous image" or "Next image" (owner request, 2026-11-29). **"Copy link" under a capture opened large copies ITS
  address, "#view.<anchor>", and nothing else** (owner request, 2026-11-29: "it should not show a selection of link options, as
  this is not required here" - a "Link" panel of the four formats from 2026-11-27 until then). **The brand in the
  top left links to CRT's GitHub project** (`EmailTemplates.CrtProjectUrl`; owner request, the same day), never the
  website. "Download all" (`/collections/<id>/download`, `CollectionDownload`) **goes through
  ASP.NET's `FileBufferingWriteStream`: .NET 10's ZipArchive writes each entry's data descriptor SYNCHRONOUSLY even through its
  async API** (measured by `CollectionFlowsTests`' async-only stream), and Kestrel refuses that. **So the whole ZIP lies in the
  service's /tmp while it is read, and each one HOLDS A PLACE** (code review, 2026-12-07, Security: anonymous readers reading
  slowly kept hundreds on the disk the data trees share): 4 at once from everybody, 1 per connection (`ReservedDiskGate`, the
  kind of gate feedback's uploads hold too), every byte the ZIP can take reserved against `MinimumFreeDiskBytes` with the others' and its buffer
  limited to that (`CollectionDownload.BytesToReserve`), read at 16 KiB a second at least and within 30 minutes - else a 503 page in
  words (`CollectionPages.DownloadNotNow`), the captures still one click each.
- **"STOP SHARING": THE PAGE OFFLINE, THE SAME LINK BACK** (owner decision, 2026-11-27: "Offline, same link back"; migration
  0028's `unshared_utc`, `PUT /api/collections/<id>/sharing`, `CollectionFlows.SetSharedAsync`; CRT's `SharingStoppedUtc`,
  `IsOnline`): its link then says only that it is not shared at the moment (`ShownCollection.IsWithheld` - its pictures and
  "Download all" too) to all but the administrator, who sees it, said so; its captures and date stay. "Share" - the content sent again - brings it back (`ReplaceContentAsync` clears it).
- **A DELETED COLLECTION'S PAGE STAYS FOR GOOD, AND SAYS WHAT IT WAS AND WHY IT WENT** (owner request, 2026-11-27: "keep this page
  forever"; `CollectionPages.Deleted`): its row is never deleted - only its words and captures (`MarkDeletedAsync`, and the
  comment rows of one from before 17.0.0).
  **And nothing deletes a collection from THIS COMPUTER but its own "Delete collection"** (owner request, the same day): a page
  whose time is up, or taken down, only makes CRT forget the page (`CollectionWindow.ForgetPage`); "Share" makes a new one -
  unless the administrator took it down FOR GOOD (below), which the window says in the server's words (`GoneLine`).
- **"Attach collection to worklog" COPIES the captures in** (owner decision, 2026-11-27: "A copy of its captures"; "Attach to
  worklog" until 2026-11-28 - owner request; `CollectionWorklogAttach`,
  `Main.AttachCollectionToWorklogAsync`): each a photo of a worklog of the workbook worked in on the COLLECTION'S board, picked in
  the capture's own dialog (`WorklogAttachCaptureWindow.InitializeForCollection`, no comment box), its comment its place,
  settings, reading and note (`CollectionSharing.WorklogCommentOf`), and the page's link under "Links of interest"
  while it is up; "Create new worklog" only while that board is the one shown, **its editor modal to CRT's window, never the
  collection's** (code review, 2026-12-07: CRT's window stayed usable, `PictureReads` disposed the schematic image the editor
  drew, and the render thread took CRT down). A thumbnail clicked opens the capture in the
  worklogs' zooming viewer. ("Looks wrong", a mark per capture, went the same day - owner request.)
- **A capture is a plain PNG or nothing** (`CollectionPng`: only the chunks a picture needs, every checksum, exactly
  its rows, nothing after its end) - **so what CRT's encoder writes must pass it, tested on SkiaSharp itself**
  (`CollectionPngEncoderTests`, as Avalonia.Skia's `ImageSavingHelper` encodes): the headless UI tests draw with stubs
  (`UseHeadlessDrawing = true`) whose `Bitmap.Save` writes NOTHING, which a first test there read as Skia failing.
- **The server's folder is an OPTIONAL setting, `CollectionsRoot`** - not set, sharing is off (503, in words) and the
  service starts; the units name it in `ReadWritePaths=` with a "-" (systemd starts without it). Moving the pictures to
  another disk later is a change to the shipped units.
- **NO COMMENTS** (owner request, 2026-11-28: "do remove comment possibilities etc." - comments on each capture, written on the
  page by anybody signed in and answered in CRT's window, lasted from 2026-11-26 until then, server 14.1.0 to 16.1.0; in git
  history should they come back). The pages and CRT take none; those written stay in `collection_comments`, shown nowhere, no
  migration dropping the table. **What a page shows of a collection is ONE question, `CollectionFlows.FindShownToAsync`** (and
  `FindShownImageToAsync` for a picture, which reads that capture's rows alone): live - not deleted, its time not up
  (`IsGone`) - and, its sharing stopped, the administrator's alone to see.
- **THE WEBSITE'S SIGN-IN IS THE ADMINISTRATOR'S ALONE - CRT'S SESSION IN A COOKIE** (owner: "30 days, like CRT"; since
  2026-11-28 - "I (as web admin) still want to be able to see all collections, so I can control it looks correct" - nobody else
  signs in there: the right password of any other account is refused in words, `AccountPages.SignInAdministratorsOnly`, its
  session ended at once - **and another account's session a browser kept from before is ended and its cookie dropped the
  first time it comes** (`WebSessions.ReaderAsync`; code review, 2026-11-28, Security); `WebSessions`, `/account/sign-in` and
  `/account/sign-out`): HttpOnly, Secure, SameSite=Lax, NAMED PER
  INSTANCE and **SENT ONLY WHERE IT IS READ** (`WebSessions.CookiePaths`: `crt_session` on "/collections/",
  "/account/sign-out" and "/account/sign-in", `crt_session_crt_test` on the same under "/crt-test/" - code review, 2026-11-27,
  Security: on "/" the live token, with every right of the account, went to every page of the site, the test instance's
  among them; the "/" cookie of 14.1.0 is taken away FIRST as one is kept, as ASP.NET's delete drops the headers before it
  whose path it is a prefix of), **written again at every page signed in** so the browser keeps it as the session slides,
  **and a sign-in over one ends the session the browser held** (`WebSessions.EndEarlierAsync`). **Every form that acts is
  refused from another website first** (`AccountPages.IsFromAnotherSite`), **then needs the session AND its token**
  (`WebSessions.Csrf`: made from the session token, so nothing is stored - a hidden field on each form). **After signing in
  it goes back to a collection's page of this site only** (`WebSessions.ReturnPath`: `/collections/<id>`, a `#` anchor, or
  the list `/collections/` - never a path a link names, which would be an open redirect). A signed-in page is
  `Cache-Control: private, no-store`.
- **"ALL COLLECTIONS" IS THE ADMINISTRATOR'S LIST, AND THE WEB'S DELETE THE ADMINISTRATOR'S** (`CollectionListFlows`,
  `CollectionPages.List`, `GET /collections/`; "Your collections" until 2026-11-28, with a reader's own, those commented on,
  the newest comments and "Lock account" beside each owner - account locks are SQL again): every collection not deleted,
  newest first (in pages of 200), each a link to its page, its sharing stopped flagged; nobody else gets a list
  (`ListSignedOut`). **A TABLE, A COLLECTION A LINE, UNDER EVERY COLLECTION COUNTED AND A CHART OF NEW ONES PER DAY** (owner
  request, 2026-11-29: "one collection per line and maybe in a table format ... some kind of total counters ... active ones
  and deleted ones. Maybe also some graphs showing created collections per day"): headline, hardware, board, oscilloscope,
  images, views, shared, deletion date (`CollectionPages.ListColumns`; an oscilloscope "Rigol DS2202A" there, no "|" - owner request,
  2026-11-29, `BrandAndModel`); tiles of every collection ever shared
  (`ICollectionStore.CountTotalsAsync` - one whose time is up counts as expired, swept or not); the chart
  (`CollectionChart`, inline SVG drawn by CLASSES alone - the Content-Security-Policy allows no style attribute - each day's
  count in its `<title>`) over 30, 90 or 365 UTC days (`?days=`, `CollectionListFlows.DaysOf`), **its scale, bars and dates
  CRT.Data's `DailyBarChart`, which the "Maintainer" tab's views per day (`ViewsChartGeometry`) draws by too** - never a second
  copy of either. **A page shown is a VIEW** (`collections.view_count`, migration 0034; `CollectionFlows.CountViewAsync`):
  every showing of a live collection's own page to anybody but the administrator - never its pictures, its ZIP, a withheld
  or deleted page - kept on a deleted row, so the total is of every collection ever shared; a count that fails is logged
  and never fails the page. **The web deletes a collection for the administrator alone** (`POST /collections/{id}/delete`, asked
  first at `?remove=1`): whoever shared it deletes it in CRT, whose window would not know of a delete made elsewhere until
  its next send (`CollectionClient`'s `GoneFromServer`). There is no administrator's screen for collections in CRT - the web
  list is it. **A collection's page shows the administrator only that delete - no "Signed in as ... | All collections | Sign
  out"** (owner request, 2026-11-30: "I do not want to see these texts and links"); the list keeps it (`SignedInLine`).
- **"DO NOT ALLOW IT TO BE SHARED AGAIN" - THE ADMINISTRATOR'S DELETE FOR GOOD** (owner request, 2026-11-30: "an option of NOT
  allowing the user to reshare this again, as it might then have violated something, since I am deleting it"; server 20.0.0,
  migration 0035): a checkbox in the delete's question, unchecked as asked (the form's `forGood`). Checked,
  `ICollectionStore.MarkDeletedForGoodAsync` deletes it as the administrator, marks its row (`resharing_blocked_utc`) and lists
  every capture it showed in `collection_blocked_captures`, one transaction. **The CAPTURES are what is refused, under ANY key**
  (`CollectionFlows.RefusedForBlockedCapturesAsync`, in `CreateAsync` and `UpdateAsync` before anything else, 403 naming them -
  `BlockedCapturesLine`): CRT forgets a page it hears is gone, key and all, so its next "Share" is a new key - blocking the key
  alone would block nothing. The key is refused too (`IsOwnerBlockedAsync`), and its routes answer 410 in CRT.Data's
  `CollectionRules.TakenDownForGood`, the sentence CRT's window shows. **A pinout drawing is never blocked** - CRT's own drawing
  of a chip, the same for everybody capturing it. Another collection already showing a blocked capture stays up until its next
  share or the administrator's delete. Kept through the data reset - the administrator's decision, not anybody's contribution.
  **A collection deleted already has no captures left to list, so "for good" on it blocks nothing and says so** - a page of its
  own, never "done" (`CollectionFlows.DeletedAlreadyNothingBlocked`, `CollectionPages.NothingBlocked`; code review, 2026-12-07).

#### Schematics (`Tabs/Schematics/`)

The most complex tab: schematic/PCB images with three overlay layers (component highlights, the
interactive KiCad overlay, user-drawn traces), the label editor, and the MiniPro IC-test panel.
"Add worklog" starts area-marking mode; the drag opens the full editor on the drawn area (there is no
quick card). **Find the right partial here before grepping** (the map is repeated in
`TabSchematics.axaml.cs`):

**ROOM ROUND THE IMAGE, SO ITS BADGES COVER NONE OF IT** (owner request, 2026-11-13: "fully visible and not so close to the top
that its info badges blocks something ... the cropped one ... with some padding to its borders ... the "original" one is displayed
as-is today"; every rule `ImageFrameGeometry`): the first view, and the furthest it zooms out, leave 80 above - under BOTH rows of
badges, the second a component or pin pointed at adds (owner request, 2026-11-17; 44, under the first row alone, until then) - and
16 at the other sides. **What is fitted there is the image's CONTENT, its own empty border left out** (`BlankBorder`, its rows and
columns of one color from edge to edge, read off its pixels as it is decoded - `BlankBorderOf`; a stand-in thumbnail's too), **so a
cropped and a padded image show their board in the same place** (owner request, 2026-11-17: "no matter if I have inserted empty
spacing or not, then the actual PCB should be displayed same place" - the owner's padded "PCB Top" kept its own room, and showed its
board lower and smaller than "PCB Top CROPPED", from 2026-11-13 until then): the room is less than nothing where the border is wider,
the image reaching past it, or the panel's edge. **The image stands inside that frame in a layer as large as the overlays** (`SchematicsImageHost` carries the view's
matrix, the image its Margin), **and EVERY content rect takes the same frame**: the tab's `GetImageContentRect`, and each overlay's
`RectGeometry.GetImageContentRect(size, pixels, ContentFrame)` - a new overlay drawing on the image takes `ContentFrame` too, set in
`ApplyImageFrame`, or it draws beside the image. The frame is rounded to the screen's pixels as layout rounds a Margin. The headless
platform keeps no pixels, so a test hands the border over (`ShowImageForTests`).

| File | Owns |
| --- | --- |
| `TabSchematics.axaml.cs` | Construction, `Initialize`, fullscreen/splitter layout, the trace colour palette, shared helpers |
| `TabSchematics.Types.cs` | Private data types shared by the parts |
| `TabSchematics.Viewport.cs` | Zoom, pan, the transform matrix |
| `TabSchematics.Input.cs` | Pointer, wheel, gesture and keyboard handlers - these only dispatch |
| `TabSchematics.Thumbnails.cs` / `.ThumbnailsDetach.cs` | Thumbnail loading, order and selection, and the detached window mode. The panel itself - in the tab, the detached window and beside fullscreen - is ONE control, `SchematicsThumbnailGallery` (auto-fit, never scrolled; owner request 2026-10-15). **The selection and the label editor's lock are the TAB's** (`SelectedThumbnail` - a field, never a list bound to the tiles, which a drag's lift emptied - `SelectThumbnailFromGallery`, `IsThumbnailNavigationLocked`, `CancelThumbnailDrags` before the tiles are replaced): a gallery shows them, listens only while in the visual tree, handles EVERY press and release on a tile (the ListBoxItem selected on a press, on a right press, and on another finger's release), selects on its own pointer's left release, and never passes on what its own ListBox does by itself - each "nothing selected" from a lifted tile or a Ctrl+click once blanked the view. **Emptying the tiles tells the tab first, its list last** (owner report, 2026-11-03): a list set in between read the tile it let go of from the empty collection and threw, and Main's load died there - no pictures, no message, "not a picture of the board shown" - so a gallery shows a selection lost that way once its list has caught up (`IsThumbnailsChangeUnderway`) |
| `TabSchematics.Highlights.cs` | Component highlight overlays, blink, hover UI, labels |
| `TabSchematics.LabelEditor*.cs` | Label editor lifecycle, interaction, snap context, test seams, and the components not marked on the picture (`.Unmarked.cs`) |
| `TabSchematics.Worklog.cs` / `.Worklog.TestSeams.cs` | Worklog overlay, area drawing and moving |
| `TabSchematics.KiCad*.cs` | KiCad load, panels, rendering, render cache, geometry, hit-testing, calibration |
| `TabSchematics.Settings.cs` | Board-level and global setting rows |
| `TabSchematics.PinsOnImage.cs` | The pins of the components selected or pointed at, on a board's KiCad pads (owner requests, 2026-11-17): "Hold SHIFT to number pins on hover and select" - every pad numbered while SHIFT is held, pin 1 told apart (`PinNumbersOverlay`, drawn in the panel's own coordinates so a number reads at any zoom; `PinBadgeGeometry`); "Show color for pin direction" ("Show pin direction" until the owner's rename, 2026-11-17; greyed out while the pins are not numbered) - each number in its direction's colors, the pinout's (`ComponentPinDirections`, the hover badge's "Direction" too), else in the grey of no direction, pin 1 filled orange - **and while numbers are in their directions' colors a legend stands among the panels at the bottom left, right of "Important KiCad signals", one a line** (owner question, 2026-11-17: "I think we need a legend somewhere that can explain the colors?", then "show vertically and right to the "Important KiCad signals" panel"; `PinDirectionLegend`, its ground `Schematics_Panels_Bg` in `ThemeContrastTests`): every direction in the pinout's words, always all four so it stands still as the pointer moves, and pin 1's ring. **Pin 1 of a component selected or pointed at is ALWAYS marked in orange** on an image with KiCad pads (owner decision, 2026-11-17: "remove the "Mark first pin on component" checkbox, but keep its functionality enabled per default, so everyone gets this"; `IsMarkingFirstPin`) - its stored per-board values, `schematicsMarkPin1OnSelectedComponentByBoard`, stay written as found for CRT 3.x - **and, not numbered, FRAMED IN BLACK, a line just outside the orange** (owner requests, the same day: "the "normal" first pin marking having this 1px 2xblack border so it is more visible", then "I do not want the inner black border"; `PinNumbersOverlay.FirstPins`): in the panel's own pixels, as the KiCad overlay's lines scale with the zoom. **The two rows of badges in the top left corner stand over the pins' numbers and the components' labels** (owner report, 2026-11-17: "the "Khaki" badges are shown below the pin numbers"; ZIndex 110 - labels 100, numbers 101, parked worklog badges 150, panels 200). **"Show gates inside the ICs" is GONE** (owner decision, the same day: "It becomes too weird to look at - at least for now") - each IC's pinout laid over it, pin on pad, laid out again for the pads, its text upright on a bottom view; in git history (2026-11-17) should it come back. SHIFT reaches the tab from wherever the keyboard is (`Main.NoteKeyModifiersForSchematics`) - **in a text box only once held `Main.ShiftHeldInTextBox` with nothing typed** (code review, 2026-11-18: capitals typed in the component filter numbered the pins and took them away again), let go of as the tab is left or CRT's window goes behind another; **no pin is numbered while the label editor, a worklog's area or "Draw trace" is on**, whose SHIFT is their own |
| `TabSchematics.PictureTools.cs` | "Mark components"/"Align KiCad" asked for from the Contribute tab, and their bar (Done/Cancel) |
| `TabSchematics.ViewTools.cs` | Panning with the right OR middle button (`TryBeginPan`, every mode) and the one-time tip saying so; "Draw trace" |
| `TabSchematics.PictureReads.cs` | The schematic images read off the UI thread, the last `PicturesKept` (3) kept (`PictureReads`) |

**The schematic image shown is read through `PictureReads`** (2026-11-16, performance walkthrough - it was decoded only after
every thumbnail, twice, and never kept): Main starts the read in the board load's pool pass (`StartReadingPicture`), the
thumbnail stands in until it is there, and going back to a board just shown decodes nothing. **`PictureReads` owns the
bitmaps** - it disposes one only once it is neither shown nor among the last kept, on the UI thread; nothing else disposes
them. **The KiCad overlay is drawn again only when what it shows changes**: the hovered net names compared before anything
is redone (`SetHoveredKiCadNet`), the hovered component's references part of each NET's look only where they meet it
(`KiCadOverlayCacheKeys.ActiveReferencesOnNet`), never of the whole overlay's generation; and a KiCad calibration is read
from the board file once per stamp (`BoardComponentHighlightStorage.BoardFileCalibrations` - every pointer move re-read the
whole board file).

**The view's small tools** (CRT 4.0 step 5's slice 5a, 2026-10-29): **traces are drawn and changed
ONLY while "Draw trace" is on** (the plan: "Traces are drawn only with Draw trace") - off, a press on
the picture never starts, bends or deletes a trace (a right-click on one pans, a left one selects),
and `PolylineManagement` is not consulted at all; Escape stops it at WINDOW level
(`Main.OnMainKeyDownCloseSinglePopup` - the component filter usually holds the focus) **but only while
the Schematics tab is shown** - elsewhere Escape is the box's it was pressed in (code review,
2026-10-29) - and so do leaving the tab, another tool, another board and no picture (also one with no
file). **Another board or no picture DROPS a point being dragged, never saves it**
(`SetDrawingTraces(false, navigating: true)` -> `StopEditing(saveDrag: false)`): saved, the old
picture's traces went under the new board's key. **A picture's traces are its own** (third review,
2026-10-29): a picture switch lets the last ones go AT ONCE (`LetGoOfTraces` - before the decode, which
left them editable under the new name), they are read with the picture (`ReadTracesFor`), and they are
changed or SAVED only while they are the chosen picture's (`TracesAreThePictures` - the save handler and
`CanEditTraces` in the input; none chosen or none read is never a match). **While another tool is on** (the label editor, a
worklog area, aligning KiCad) **"Draw trace" is greyed out, its tooltip saying why**
(`FollowToolsInDrawTrace`, from `FollowPictureTool` and the worklog area's begin and cancel) - and a press
on it greyed out is not the picture's (`IsPointerOnDrawTraceButton`: a disabled button takes no pointer,
and the label editor lost its selection); "Done
drawing" is PLAIN - it turns a mode off and saves nothing (second review, 2026-10-29). **A "Has KiCad data" badge stands beside
"Draw trace" while the schematic image shown has the board's KiCad traces on it** (owner request, 2026-11-12: "a discrete
badge ... This info should show per schematic image"; `KiCadDataBadge`, set with the KiCad settings' rows in
`UpdateInteractiveCadTraceHoverModeUi`) - the "Schematics" tour's trace step frames it, so that step shows only where it does.
**"Loading KiCad data..." takes its place while the board's KiCad project is read** (owner request, the same day; never both -
`ShowKiCadBadges`), **and the row - the badge and "Draw trace" - stands LEFT of the "Traces visible" panel, never over it**
(`SchematicsViewToolsRow`). **"Draw trace" stays solid under the pointer, with a hand** (owner request: the theme's hover fill let
the schematic image show through - its own style in the markup). **A middle drag pans as the right one does**, and only a
right click that did not move is a click (a component's highlight). **The one-time tip** sits under the
picture's name until "Got it" or the first pan (`UserSettings.SchematicsPanHintSeen`). **"Global
settings" is a panel as the two beside it** (owner request, 2026-11-05: "use that name again instead of the gear icon" - a gear
button's popover from step 5 until then), its "Collapse" remembered (`schematicsGlobalSettingsPanelExpanded`), shown only
while a row is - every row is a KiCad one. **The three panels - "Global settings", "Labels visible", "Important KiCad signals" -
collapse and expand by a left press on their headline and the room around it too** (owner request, 2026-11-06; `OnPanelHeaderPressed`,
the header's border taking the panel's padding back); a press on the button is the button's, never a second toggle.

**Enter turns "Blink selected" on and off on the "Schematics" tab** (owner request, 2026-11-14 - CRT 2.x's key, never carried
over; `Main.KeyIsForBlink`, the window's tunnel key handler): from the filter, the lists or the schematic image - never from
another text box, a button or a drop-down, nor while a picture tool, "Align KiCad" or a worklog's area is on. **The data
check's icon itself turns while a check runs** (owner request, 2026-11-14; a dashed circle stood 2px right of and 4px below it
until then): its TextBlock takes its glyph's size - arrows-rotate fills its em box exactly (`FontAwesomeAssetTests`) - and turns
about its centre (`Main.DataSyncStatusIconSpinAngle`). **The "KiCad nets" panel is as wide as its widest line** (owner report,
2026-11-14: a MaxWidth of 250 cut "Connected to:" lines off).

#### Maintainer (`Tabs/Maintainer/`, logic in `Handlers/Maintainer/`)

**"Maintainer" is ONLY the role** - a person in a board's pool; the person who owns this project is
"the project owner" in every document and comment. The ACTIVITY is "review" (`ReviewEndpoints`,
`/api/review/...`, `ReviewSummary` keep their names). The tab was a separate application until
2026-09-29.

- **Shown only when "Enable Maintainer tab" is ticked** (`UserSettings.EnableMaintainerTab`, default
  off), between Contribute and Configuration. `Main.Maintainer.cs` owns visibility and layout: while
  selected, the sidebar and the worklog bar collapse; `LeftPanelWidth` is never saved as 0. "Hide
  the Maintainer tab while no work is waiting for me" shows it only while its badge counts something
  (`MaintainerModes.TabIsShown`) - never taken away while it is on screen, holds unsaved edits, or
  before both lists have been read.
- **The remembered sign-in is restored at launch, quietly** (`RestoreInBackgroundAsync`, never in the
  constructor) for the tab's badge. The token is DPAPI-protected on Windows and not stored elsewhere
  (`ReviewSessionProtection` - its entropy string must not change). **The API's `refreshToken` IS the
  bearer token**; there is no access-token exchange.
- **A sign-in on the tab is the sign-in for the whole of CRT** (`SignedInChanged` ->
  `Main.ShareMaintainerSignIn`): the Feedback tab and the Submit dialog use the account's address,
  read only, and submissions go with the account's token. `ContactAddress` is the one rule. It stays
  shared whatever the Configuration tab says, until signing out.
- **AN ACCOUNT IS A MAINTAINER'S, MADE BY AN INVITATION - NOT FOR EVERYBODY** (owner decision, 2026-11-28: "Entirely remove
  the new "Account" possibility, as I have regret this implementation. It is too soon to ask for this, so I do not want the
  possibility for everyone to create an account. This should of course continue to work as-is for the "Maintainer" tab" -
  accounts for everybody, the account icon right of the theme's and "Create an account" lasted from 2026-11-25 until then,
  in git history should they come back; server 17.0.0). The Maintainer tab's **Sign in** opens `AccountWindow`
  (`Main/Account/`, `Main.Account.cs`, `SignInWanted`) - **Sign in**, **I forgot my password** (ask for a code, then the
  code and a password, the web page's two steps), **I have an invitation**, and signed in **My account** (`MyAccountView`,
  ALSO under the tab's Account screen) - and nothing else in CRT's window offers an account (`MainAccountTests`). **The
  session is the Maintainer tab's** - the window hands a sign-in over (`AccountHost.UseSignIn` ->
  `TabMaintainer.UseSignInAsync`) and works on the tab's client; never give the window a session of its own. An account that
  maintains no board and is no administrator is said so on the tab instead of the queue (`ApplyStanding`, from GET
  /api/accounts/me). The words a mail, the window and the web pages share are CRT.Data's `AccountWording`. **`POST
  /api/accounts/register` stays MAPPED** - CRT 4.0.0's surface, `crt-4.0.0.txt` - and answers 403 in words
  (`AccountEndpoints.RegistrationClosed`); `GET /api/accounts/verify` still answers a link mailed before. The first
  administrator of a new database is a row put in by SQL and its password set with "I forgot my password" (INSTALLING.md,
  step 10) - an invitation needs an administrator to send it.
- **NO REQUEST SAYS WHETHER AN ADDRESS HAS AN ACCOUNT** (owner decision, 2026-11-25: "I do not think any address should be
  revealed, no"): **an address not confirmed cannot sign in**, answered as a wrong password (`AccountFlows.LoginAsync` - the
  same Argon2 work, a failure counted for the limiter), and **only a confirmed account holds a display name**
  (`IAccountStore.IsDisplayNameTakenAsync`, `AccountFlows.ConfirmAddressAsync`: the second of two accounts to confirm one
  name gets it with "-2" after it, and a mail). While anybody could register, an account made was told apart by what
  followed; the rules stay for the accounts left unconfirmed from then. Every way an address becomes confirmed goes
  through `ConfirmAddressAsync`; an account left unconfirmed confirms it with "I forgot my password", whose code does.
- **A DISPLAY NAME IS UNIQUE AND OF ONE RULE** (owner requests, 2026-11-25: "it needs to be unique for all users", "only
  normal A-Z + 0-9 and then some common special charatcers like: +-/@.[]() ... max length 30"; 2026-11-26: spaces and "_"
  "allow those two also" - a space never twice in a row): CRT.Data's `DisplayNames`,
  2 to 30 characters, unique ignoring capitals, never "You" nor holding the WORD "Administrator" or "Owner" (code review,
  2026-11-27, Security: "Dennis (Administrator)" read in CRT's collection window as an administrator's comment; server
  15.0.0) - asked of a name being SET ("My account", an invitation), on the server (`AccountRules.ValidateDisplayName`,
  `IAccountStore.IsDisplayNameTakenAsync`) and in CRT. A name set before is kept; no unique index holds it (old names may
  share one). Labelled **Display name**, "Name or handle" until then.
- **THE ACCOUNT WEB PAGES** (server 13.0.0, `/account/` - Apache forwards it, INSTALLING.md): "I forgot my password" with
  the code typed on the page, the ADMINISTRATOR'S sign-in (since 17.0.0 - "THE WEBSITE'S SIGN-IN" under the oscilloscope
  collections) and the page a confirmation link mailed before 17.0.0 opens (`/api/accounts/verify` answers it too). A rim
  over the very flows the JSON routes call (`AccountPageEndpoints`), the HTML pure and tested (`AccountPages`): every word
  typed encoded, no script, one style block allowed by its hash in the Content-Security-Policy - change `AccountPages.Css`
  and the hash follows by itself. **A page that acts on a signed-in person takes the website's sign-in AND its token**
  (`WebSessions` - the administrator's delete of a collection) - never one without both. **A form posted from another
  website is refused** (`AccountPages.IsFromAnotherSite` - `Sec-Fetch-Site`, else an older browser's `Origin`; code review,
  2026-11-25, Security: the mail budget is per internet connection - an IPv4 address, an IPv6 /64 since 2026-12-07, counted and
  recorded as one step under `AccountFlows.MailGate`, as are failed sign-ins - so a hidden form elsewhere spent every visitor's), which is why
  the pages' `Referrer-Policy` is `strict-origin` - `no-referrer` makes a browser send `Origin: null` with their own forms.
- **The tab's badge** (`MaintainerModes.TabAttention`): the two queues' attention counts ADDED UP - and,
  for the administrator, the oscilloscope models waiting (the queue answer's `OscilloscopeModelsWaiting`,
  badged on the Management tab and on its "Oscilloscope models" entry too - owner request, 2026-11-07: "indicate
  which menu item to choose in the 'Account'"; 2026-10-29), and the models screen's own read sets that count at
  once (`OscilloscopeModelsView.ModelsWaitingRead`). One rule: `UpdateModeBadges` calls
  `MaintainerModes.TabAttention`. Which screen the tab OPENS on is the two queues' alone
  (`QueueAttention`). No tooltips on it. A 401 clears what it counts.
- **Another submission chosen takes the decision bar and the removals with it, until its own detail
  arrives** (code review, 2026-11-02; `ShowSubmission`), and `DecideAsync` refuses without a detail of the
  submission selected: the removal list, the version and the approval state all come from it.
- **A 403 on the queue is an answer, not "could not ask"** (code review, 2026-11-02;
  `EmptyListsNoLongerAllowed`): the queue and BETA lists empty and the badges count nothing, unless a
  table holds unsaved changes. **Every read drops an answer for a session no longer in use**
  (`IsSessionInUse`). **The BETA screen's plan is read again when the maintainer asks** - the screen's
  button or coming back to the tab - when none is held, it carries a refusal, or a publish was just
  refused (`ProductionDisplay.PlanIsWorthReadingAgain`); never one that can be published, or its tick would
  go, nor for the administrators-only refusal alone.
- **The minute check** (`QueueRefreshRules.MinuteCheck`): everything while on screen with CRT in
  front; otherwise only the queue and the BETA list while the badge can be seen. Every request slides
  the 30-day session (accepted with the request). Nothing open is reloaded unless its row changed.
- **Five screens as a tab strip** - Boards, "Queue: Contributor submissions", "Queue: Awaiting push
  from BETA to stable", Management (the administrator's alone), Account. **Their labels are CRT.Data's `MaintainerScreenWording`** - never write
  a screen's name as a literal. Switching screen HIDES, never closes. With nothing waiting, the tab
  opens on Boards (`MaintainerModes.ScreenOnOpening`); the queues open on the last-looked-at entry
  (`MaintainerModes.EntryToOpen`).
- **Account**: every maintainer has "My account" (name, address, password, Sign out -
  `MyAccountView`; the session alone is enough, no current password - an accepted risk) and "Server
  version", and nothing else. **"Server version" is panels, then the server's changelog** (owner requests, 2026-11-24:
  "make the "Account" page a little prettier ... so it is more easy to overview", 'have a "Changelog" like there is in
  "About"'; `ServerVersionView`, words and states `ServerVersionDisplay`): "Server", "Automatic updates" and, while any
  wait, "Mail" - each drawn as "Board status" draws its panels (an edge and an icon per state, a line in words, the
  facts in two columns, values bold) - and under them RELEASE-NOTES.md as the server sends it (above, "THE SERVER'S
  CHANGELOG"), one virtualized list as the "About" tab, built again only when its text changed.
- **Management** (owner request, 2026-11-07: 'a new tab named "Management" (shown before "Account") - it should only be
  visible by me ... show a "lock" icon. Then move all the menu items from "Account" into there'; `TabMaintainer.Account.cs`,
  `ShowManagementScreen`): the administrator's entries - Maintainers, Order of boards, Unused files, Rebuild checksum
  manifests, Delete a board, API usage, Oscilloscope models, Reset contribution data - its TAB padlocked and shown only while
  the server says the account is one; the entries carry none. Signed out, or another account, the tab goes and a screen on it
  goes to Account (`ShowModeAsync` sends a non-administrator there). It opens on "Oscilloscope models" while one waits, else
  on "Maintainers" (`EnterManagementAsync`). The server's sentences name it through `MaintainerScreenWording.ManagementQuoted`.
- **The submission view IS the table** (`BoardTableEditor.Open(BoardTableDocument)`, document mode;
  Save raises `SaveRequested` and the host saves it as an AMENDMENT, decided by the server's
  `AmendSubmissionFlow`). A submission has three views (Board data, Files, Contributor); switching hides.
  A NEW board's table is compared with the submission itself, so it starts white. What the table
  cannot show (highlight and calibration changes, check findings) is listed above it (`ReviewNotInTable`).
  **A file replaced under its own path colours nothing - the Files button's COUNT says it**
  (`SubmissionViews.ChangingFiles`). The queue is grouped by board with DISABLED heading items, so it is
  read by ITEM, never by index. Approve is green, the others red; Approve stays last.
- **A board has six views** (Board data, Files, Contributor, Maintainer, History, Statistics). Board
  data and Files have a **Data source: BETA | Stable** switch; stable is read-only. **A Board data edit goes STRAIGHT TO BETA** (save -> `edit/check` -> a reason in
  `PublishBoardChangeWindow` -> `boards/edit`), read-only for a board the account does not maintain
  or one waiting under BETA > Stable. The table and files are read again when BETA moves
  (`BetaContentHash`), never under unsaved edits.
- **A board's email addresses go only to its own maintainers and the administrator** (owner request,
  2026-10-05; `BoardDetailAnswer.AddressesHidden`): anybody else sees names, and the Contributor and
  Maintainer views say so (`BoardsDisplay.AddressesHiddenLine`).
- **A new board is PLACED in the drop-down lists before it can be approved** (`BoardPlacementView`,
  the same drag as `ListRowDrag`). Two boards may never share a hardware name + board name
  (`MasterListing.NamesTakenBy`). **The way there is one press** (owner report, 2026-11-05: "where can I set this?"):
  an amber panel over the board's views with "Place it in the drop-down lists" (`BoardSections.PlacementNotice`, gone while
  the Maintainer view holding the place is shown), and the same button on the queue's "why Approve is off" panel
  (`TabMaintainer.GoToPlacementAsync`) - neither button for an account that may not place it.
- **File trees** (`FileTreeView`, model in `Handlers/FileTree`): changed files in the table's colours,
  sizes on every row, hover card, double-click to open (BETA/stable files from their PUBLIC addresses -
  the token is never sent there). Never inside a ScrollViewer.
- **The Contributor view is the contributor's record**; no text a user reads calls a contributor
  "their", "them" or "they" (owner request) - the wording classes' tests assert it.
- **Every person the tab names is BOLD, by the name on the account** (owner request, 2026-10-09):
  maintainers and contributors go through `PersonRuns` (drawn by `TabMaintainer.ShowCounts`); the
  server's history (`BoardHistoryRules`) names whoever did a thing and whoever a pool change names by
  account name, the address only without one. A pool change reads "Maintainer added: **Anna**" /
  "by **Dennis**". A line with bold runs has `Text == null` - tests read it through `TabMaintainer.TextOf`.
- **No stage line under a board's name** (owner request, 2026-10-09: the three numbered cards -
  Submitted, BETA, Stable - and their "Now:" sentence were removed as confusing, "and then decide
  later"; `BoardStagesDisplay` is in git history). **Why BETA's table cannot be changed is an amber
  panel of its own** (`ReadOnlyNotice`), and **so is why Approve is off on the queue**
  (`BeforeApprovingNotice`; owner request, 2026-10-09: "The UI should have a uniform and consistent
  look"). Both sit DIRECTLY ABOVE their view switch, said whichever view is open, and both are
  App.axaml's `Border.Notice` with a `TextBlock.NoticeIcon` and `TextBlock.NoticeText` -
  a new "why this cannot be done now" panel uses those classes, never its own colours. **The words are
  NOT bold and the icon stands in the MIDDLE of them** (owner request, 2026-10-30, of the Contribute
  tab's local-draft notice - the same look everywhere; a person named keeps the bold of its own run). The read-only
  reason comes from the board's DETAIL (`BoardDetailAnswer.MayEdit`/`MayNotEditReason`, the table's
  own rule on the server) or BETA's table, whichever was read last - so it is there before Board data
  is read. The line above BETA's table says what happened and what the table is, never why it is
  read-only (`BoardSections.TableNote`; `ReadOnlyReason` is the panel's).
- **"Compare sources"** (owner request, 2026-10-09; `BoardDetailView.Compare.cs`), right after the BETA |
  Stable buttons, Board data only, remembered (`UserSettings.MaintainerCompareSources`, handed in by
  `TabMaintainer.UseRememberedComparison`): BETA's table is BUILT against the stable source's board and
  the stable table against BETA's (`BoardTableDocument.Create(otherSource, thisSource, ...)`), the
  tooltip naming "Stable source value" / "BETA source value"; file cards read the other side from the
  other source's address (`PublishedTableFileSource.Baseline`). Both tables are read when compared.
  **A file cell's place is looked up ignoring capitals** - JSON hands `FilePlaces` over without the
  server's comparer, so the source copies it into one that ignores them (code review, 2026-10-26).
  **It is off while BETA's table holds an unsaved change** (the editor's `UnsavedChangesChanged`):
  comparing rebuilds the table. A cell still in its editor counts - the box commits it first
  (`BoardTableEditor.CommitCellEdit`), and nothing rebuilds BETA's table under `IsEditingCell`. A save
  still sends BETA's live rows applied to BETA as read - never the other source's red rows. **Every
  table read or opened goes through `ShowTables`**: answers taken first, each table built ONCE against
  the other as it now is, the other rebuilt only when what it is compared with moved
  (`ApplyComparison`) - never build a table any other way. Ticked with the stable table unreadable,
  BETA's line says it is not compared and why (`NotComparedReason`, part of what it is built against).
- **The Boards list says how each board's submissions went** ("19 submissions in total; 2 rejected, 1 in
  BETA, 17 in stable" - `BoardSubmissionCounts`, `BoardOverviewFlow.SubmissionCounts`). Account's
  Maintainers and "Delete a board" list boards in the Boards list's order (`BoardsDisplay.InBoardsListOrder`).
- **Statistics has a graph of views per day** (`BoardViewsChart`, every number `ViewsChartGeometry` - its scale, bars and
  dates CRT.Data's `DailyBarChart`, shared with the website's chart of new collections per day;
  owner's choice: drawn, no charting library): 30 / 90 / 365 days, a day with none drawn at 0, the day
  pointed at written above the plot (a drawn readout, not a tooltip - see the tooltip rule). Colours
  `Chart_*` in both themes, validated against CRT's grounds.
- **Quitting CRT asks about unsaved table edits** of both tables (`HasUnsavedTableEdits`), after the
  Contribute tab's, in one continuation. The tab has no `BusyOverlay` of its own. The component filter
  never takes focus over it. The server address is `AppConfig.CrtServerRootUrl` (no "/api");
  `CrtServerBaseUrl` adds "/api" for `SubmissionClient`.

### Data layer

`shared/src/CRT.Data/` (Avalonia-free `net10.0`, namespace `Handlers.DataHandling`) holds what the app, the
server and the Maintainer tab share: the board schema and readers/writers (`BoardData`,
`BoardDataReader`, `BoardDataWriter`, `BoardWorkbookSchema` - both directions, round-tripped by
reflection in its tests - `BoardWorkbookWriter`/`BoardWorkbookStyle`), the table editor's model, the
checks (`BoardDataChecks`), placement, search, the contracts and wordings, and the logging seam
`CrtLog` (null sink by default; CRT installs `AppLoggerAdapter`). **`CRT.Data` must never depend on
Avalonia.** `desktop/src/CRT.App/Handlers/Data/` keeps what orchestrates the app: `DataManager`,
`UserSettings`, `Logger` (and `ProblemsLog`, below), `WorklogManager`,
`PublishedDraftRetirer`. The KiCad loaders are CRT.Data's since 2026-11-06 (the conversion makes pinouts with
them - "THE CONVERSION MAKES EVERY BOARD'S PINOUTS" below). Check which side a class belongs on before moving it - a hidden
dependency makes a "move" a rewrite. `HighlightRectBuilder`, `PolygonGeometry` and `RectGeometry` stay
in CRT.App (Avalonia types, 21 call sites).

- **`BoardWorkbookSchema.AllSheets` is the order of every workbook written, ending in "Credits"** (the
  table's tabs have their own: `BoardTableTabs`). Readers find sheets by name.
- **NOTHING CHANGES A `BoardData` IT WAS GIVEN - AND SINCE 2026-11-16 THE SPEED RESTS ON IT** (performance walkthrough): an
  edit replaces only the sections it changes, the others the very lists they were, and the same list is taken as the same
  rows - `BoardDataDiffer` compares no section that is one list on both sides, `BoardTableDocument.HasSameRows` builds none,
  `ComponentRevert.ToPublished` hands back the draft's own list for a section with nothing of the component, and
  `CreditSuggestions` keeps each list's sorted keys while the list lives (worked out again only when its length moved). A
  list changed in place after a board was handed over would be read as unchanged: make a new list, never `Add` to a board
  someone else holds.
- **`BoardDataReader`'s cache answers only while the workbook AND its JSON sidecar are as they were
  read** (length + write time, `BoardDataReader.StampOf`; owner report 2026-10-11) - a write by
  anything (CRT, Excel, the sync) is a new read. The `ClearBoardCache` calls stay, but nothing may
  depend on one being made: after a draft write only the SELECTED board's cache was cleared.
- **Every workbook cell is read through `WorkbookCellText`** (code review, 2026-10-13): EPPlus's `.Text`
  formats a NUMBER with the current culture, and the shipped workbooks hold opacities as numbers - a
  Danish CRT read "0,3" and wrote it back. Never `sheet.Cells[..].Text` in a reader.
- **A cache keyed by length + write time trusts the stamp only once SETTLED** (`StampSettling`, 2 s):
  two same-length writes inside one clock tick share a stamp (git's "racily clean").
- **A component relabelled alone (`ComponentRelabel`) takes its highlights along** in every draft write
  and in a maintainer's amendment, by `BoardDataDiffer`'s pairing rule - like a renamed schematic.
- **How every written workbook looks is read off the shipped references** (C64 250407, C128 310378):
  the title band is BLACK with white text, the header row's height differs per sheet, and every sheet
  has the same preamble - hardware, board, revision date, a blank line, the title band, headers on row
  6, panes frozen under them. Check a change against the references' XML, not memory.
- **The Overview AXAML binds `OverviewRow`/`OverviewLink` through an `xmlns:data` mapping** - update
  `TabOverview.axaml` if you move them.

### Content (`Assets/Data/`)

**`Assets/Data` is the installers' data pack: the live CRT 4.0 tree, BYTE FOR BYTE** (2026-11-22 - the project owner
copies `app-data-v4/Data` in by hand before a release; `.gitattributes` marks it `-text`, since a line ending git rewrote
would fail its SHA-256 against the manifest and be downloaded again). **The CRT 3 Excel tree the shipped-data tests read
is `shared/tests/CRT 3 Excel data`** (`DataTreeConversionShippedDataTests`, `SubmissionRulesShippedDataTests`,
`DataTreeUsageShippedDataTests`, `KiCadSExpressionTokensTests`, `BoardWorkbookWriterTests`, `BoardSidecarWriterTests`,
`RequestBodyLimitsTests`); the MiniPro catalogue test reads the 4.0 pack's (`IcTestCatalogueShippedDataTests`). What
follows describes that Excel tree, the generations CRT 2.x and 3.x read.

Hardware reference content is data, not code: `<Manufacturer>/<Hardware>/<Board>/...`, with
per-manufacturer `Shared files` and a top-level `Generic shared files`. A master workbook
(`Classic-Repair-Toolbox.v<version>.xlsx`, sheets `Hardware & Board` and `Oscilloscope`) lists all
hardware/boards and oscilloscope SCPI command sets; each board has its own workbook and a JSON sidecar.
CRT syncs it from `classic-repair-toolbox.dk` by SHA-256 manifest, independent of app releases. **There
are two generations**: each master names its own generation of board files, and `DataManager` picks
the master by version (highest at or below the app's own); the server writes only the newest.

### The CRT 4.0 data tree (CRT reads it since 2026-10-24; the server publishes it since 2026-10-25)

Owner decisions of 2026-10-24: in CRT 4.0 board data is JSON only and every edit is made in CRT;
the Excel generations are FROZEN at the 4.0 release (2.x/3.x keep their data, and are told to update
to contribute); every board OWNS its files by name, while each file's bytes are stored ONCE under
their checksum; all existing data is migrated. **The app switched on 2026-10-24** ("Yes, do switch
now"): CRT reads and writes only 4.0 boards and drafts. **The server followed on 2026-10-25**
(server 4.0.0, API revision 2 - every 3.x CRT is told to update to contribute): it publishes ONLY
into 4.0 trees, so it is deployed on the release day, not before (INSTALLING.md, "Switching the
service to the 4.0 trees"). CRT reads a main file only at or below its own version, so running it on
4.0 data needs `InformationalVersion` 4.0.0-something.

- **Layout** (`DataTreeLayout`): a tree of its own (`public_html/app-data-v4`, `app-data-v4-BETA` -
  an installed 3.x downloads every file its manifest lists, so 4.0's files never go beside the Excel
  generations). `Data/Classic-Repair-Toolbox.v4.0.0.json` (`MainDocument`), `Data/<board id>/board.json`
  (`BoardDocument`: the nine sheets, the sidecar's three roots, the board's `files` by name + SHA-256),
  `Data/Files/<ab>/<sha256>.<ext>`, `Data/MiniPro/IC tests/`.
- **A board's identity is its board file, "<id>/board.json"** (`DataTreeLayout.BoardFilePath` - the
  main file's entries, a converted draft's marker, `NewBoardIdentity.BuildExcelDataFile`). The name
  `ExcelDataFile` stays in code for now. **Only the folder of an identity matters**: a 3.x draft whose
  identity names a workbook ("…/Data X.xlsx") reads the same `<folder>/board.json`
  (`DataTreeLayout.BoardFileFor`), so every identity of one folder is one board - the draft-only merge
  skips a draft whose FOLDER is listed (`DataManager.MergeDraftOnlyBoards`). The shared readers read
  a `board.json` as a 4.0 board and anything else as Excel (`DataTreeLayout.IsBoardFile`) - the
  converter and the server still read Excel through them.
- **CRT's data folder is "Data", as in CRT 3** (`AppConfig.DataFolderName`; owner request, 2026-11-22: "we
  keep using that folder" - the 4.0 pre-releases used "Data v4" beside it until then; every rule `DataFolders`):
  at a launch with no `--data-root`, 3.x's Excel tree in "Data" (`DataFolders.IsCrt3Data`: a main workbook at
  its top and no 4.0 main file) is RENAMED to "Data CRT 3", a pre-release's "Data v4" takes the name "Data",
  and a new "Data" is seeded from the install package. "Data CRT 3" is read while what is in it is taken over
  (its drafts, "_UserContribution" boards and own scope models - `LocalDataMigration`; 3.0.0's captures at its
  top - `OscilloscopeCaptureRelocation`) and **deleted once nothing in it is needed**
  (`DataManager.LetGoOfCrt3FolderIfTakenOver`, `DataFolders.ReasonsToKeep` and
  `LocalDataMigration.StillToTakeOver` - until then it stays, the log saying why): renamed "... (deleting)"
  first, deleted off the UI thread, finished at the next launch. Only "Data CRT 3" is ever deleted, and only
  on the default data and drafts folders; a "Data" that could not be renamed (a file in it held open) runs
  that launch on "Data v4" as the pre-releases did, and is tried again next time. A capture folder chosen
  inside 3.x's "Data" follows it (`CaptureFolderAfterSettingAside`), and keeps "Data CRT 3". **That folder,
  `UserSettings.OscilloscopeImageFolder`, is for OLD captures alone**: nothing saves into it since 2026-12-06, and
  no control shows, picks or opens it since 2026-12-19 (owner decision, asked: "Remove the whole setting") - but the
  stored value stays, as it is what the orphan cleanup keeps away from and where 3.0.0's captures are moved, and CRT
  3.x and 4.0 read it. The manifest is
  `app-data-v4`'s. The launch syncs the main file, then the listed board files; everything else (the
  store, the MiniPro tests) syncs in the background (`DataManager.IsListFile`). **A board unchecked under
  "Visible hardware, boards and schematics" - or its hardware - is not downloaded** (owner request,
  2026-11-14; `DataSyncScope`): neither its board file nor the stored files only it names (the checked
  boards' and the drafts' are; one that cannot be read, and every stored file comes); what it has here
  already stays, not brought up to date. **Checked again with its data missing or behind, Main's
  "data needed" card says so** with "Check for new data" (`Main.DataNeededNotice.cs`,
  `DataManager.BoardsWithoutData`; behind is what the last check found comparing, never downloading -
  `OnlineServices.FilesNotCurrentAsync`). With nothing unchecked a check is as it always was. The orphan cleanup maps
  the main file, its boards and the stored files they name, and **the stored files any draft lists**
  (2026-11-02: a draft keeps a published file by checksum and holds none of its bytes) - and fails closed
  as before, on a draft's board file too. **It judges by the manifest read once no data check runs** (read after its gate,
  never before - code review, 2026-12-07), **and deletes nothing while a folder of the user's own lies inside the data
  folder** - drafts, workbooks, the settings, the KiCad copies, collections, the captures waiting, the IC tests
  (`DataManager.UserFolderInsideDataRoot`; code review, 2026-12-07: a `--data-root` holding the drafts folder had them
  taken for orphans).
- **A File cell is joined to a root only when shaped as a relative path** (code review, 2026-11-02:
  `Path.Combine` lets a rooted or UNC cell replace the root, and `File.Exists` on a UNC path can leak the
  NTLM hash). Every fallback is `DraftFileResolver.PathUnderDataRoot`, never `Path.Combine(dataRoot, cell)` -
  so a test's picture row names a file under a data root it set, never an absolute path. **A draft's identity
  is held to the same shape** (`DraftFolderLayout.GetBoardFolder`, empty when `SubmissionPathRules.IsSafelyShaped`
  refuses its folders - the one place every draft path passes): a marker in a folder somebody handed over is
  read at every launch, so it reached `Directory.Exists` with nothing pressed. `DraftManager.GetBoardFolder`
  is that one rule, and a marker's board naming no folder here is not listed. **A name the
  session has seen listed is not free for another file** (`DraftSession.FileNamesInUse`: its history holds
  rows, and a row names its file). **"Bring my draft up to date" keeps a file a kept row cites**, its bytes
  copied into the draft's store (`DraftFiles.KeepInStore`); gone already, the conflict list says so. **A
  rename stopped between its move and its marker is repaired at launch** (`DraftBoardRename.RepairMovedDrafts`),
  unless the folder would collide with another; one stopped between a change of capitals' two moves goes back to where its
  marker says (2026-11-03).
- **A row names a file of its board; `DraftFileResolver` finds it** - a new file lying in the draft
  folder under its name, then the draft's board file (its store, then the tree's), then the published
  board file (pass the board identity), then an Excel-era data-root path. Every caller that opens what
  it finds passes the ROOT it was found under to `ExternalTargetLauncher` (the Resources tab too).
- **KiCad files are copied under their names** into a cache (`BoardKiCadFolder`,
  `AppConfig.KiCadCacheFolder`) - a project's sheets name each other. **A copy is named by WHAT IT HOLDS**
  ("v2-" and a checksum of the names and bytes, `FolderNameOf`; 2026-11-16, performance walkthrough - by the board
  file's path until then), so a board and its draft share one copy and `KiCadProjectLoader` one parse; other bytes
  are another folder. **A copy goes as soon as no board's KiCad files are what it holds** (owner request, 2026-11-16:
  "a temporary file should be deleted when it is not used anymore" - one nothing had used for 14 days went until then):
  which board file holds which copy is kept beside them (`BoardKiCadFolder.OwnersFileName`); a board file whose KiCad
  files change lets go of its copy at once unless another holds it, a discarded draft too (`LetGoOf`, from
  `DraftManager.DiscardDraft`), and `Sweep`, in the background after launch (`Main.SweepKiCadCopiesSoon`), lets go of
  every board file gone or changed since and takes away every copy nobody holds, and the path-named ones. So the cache
  holds one copy of each board looked at, as it now is - kept between runs, as copying a large board's again at every
  launch takes seconds. **The test processes copy into a folder of their own**
  (`AppConfig.KiCadCacheFolderForTests`, set as each App test assembly loads by `CRT.App.Tests/Shared/TestKiCadCache.cs`)
  - the suite had left some 26,000 folders, a gigabyte, in the real cache. A board shown with a draft reads
  only the draft's (the draft lists the published ones too). The "KiCad data" window's "imported"
  files are the draft's own (`BoardKiCadFolder.ImportedNames`); Remove takes a name off the draft's
  list (`DraftWorkbookStore.RemoveFiles`) - **or, for a name the published board has, puts the
  published file back** (code review, 2026-10-25: dropped, the board lost it at the next submission).
  **A listed name can say anything** (a hand-placed draft's "KiCad data/../../x"): Remove deletes a
  copy only where `DraftFiles.TryArrivedPath` finds it, and of the store only the removed entries'
  bytes - never the rest, which the session may still cite (code review, 2026-10-26).
  **The copy is NEVER made on the UI thread** (code review,
  2026-10-25: the first showing of a large board froze the window, and every KiCad render and hover
  asked again): `Main.KiCadRawPathsFor` runs on the pool while the thumbnails decode, and the
  Schematics tab keeps the paths its load used (`thisCurrentKiCadRawPaths`) - never ask for them
  per render; the KiCad data window reads its list and its report from one read on the pool
  (`KiCadDataPanel.ReadKiCadAsync`). **A replaced copy gets a LATER write time than the one it
  replaced** (`BoardKiCadFolder.Copy`): `KiCadProjectLoader` keeps its parse by path and write time,
  File.Copy keeps the source's, and two sources written in one clock tick served the old parse.
  Only the types the loaders read are copied, the cache is in the user's OWN app data
  folder (never the shared temp folder - the copy deletes what it does not want), and nothing is
  written or deleted through a folder that links elsewhere (`FolderLinks`). **An import is listed by
  a write at once, and Submit carries KiCad files not listed yet too** (`DraftFiles.ArrivedKiCadNames`,
  `SubmissionKiCadFiles.Collect`) - a project imported last was drawn, counted and not sent.
- **The files are written by `DataTreeJson` only**: the same content is always the same bytes (one row
  per line, fixed field order, "\n", no BOM); a field this CRT does not know is KEPT and written back -
  **on every row too**: every writer that rebuilds a board file from BoardData hands
  `BoardDocumentUnknowns.CarryOver` the file as it was (the draft write, the workbook writer, the
  seeder, the publish - which reads it IN FULL or stops); a new writer does the same. A higher
  `formatVersion` is refused. A row cites a file by the board's NAME (`BoardFileNames`), never a tree
  path. The checksum the store names bytes by is `DataTreeLayout.Sha256Of`, the one helper. **A
  highlight's coordinates are whole pixels, a fraction ROUNDED away from zero** (`BoardDocumentMapping
  .WholeNumber`, as the Excel-era writer rounded) - the label editor hands over real geometry, and
  refused, every rectangle drawn or moved in a 4.0 draft failed to save (code review, 2026-10-26); what
  is no number stops the write. **The main file's list is read ONE way** (`MainFileListing.Rows`: names
  trimmed, a blank hardware name the row above's) - CRT's drop-downs and the server's checks alike.
- **"Component images" is split** into pictures and scope baselines by `ComponentImageKinds` - the one
  rule, which the app's `ComponentImageQueries.IsOscilloscopeImage` asks too.
- **The converter fails closed** (`DataTreeConversion`): whatever CRT's forgiving readers would quietly
  drop (an unknown sheet or column, a value under no heading, a sidecar entry the reader skips, a
  missing cited file, an unlisted newest-generation board) is a PROBLEM, and a plan with one is not
  written. It writes only into an empty folder or a tree it wrote, never into or around the source.
  Run as `CRT.Server convert-data-tree` (INSTALLING.md, "Converting a data tree for CRT 4.0").
- **`DataTreeConversionShippedDataTests` is the proof** the release day's conversion rests on: every
  shipped board's board file holds exactly what CRT reads from its workbook today, file by file as the
  same bytes. A new column on a BoardData row type must be carried by `BoardDocumentMapping`
  (`BoardDocumentMappingTests` counts them). It reads the Excel tree from `shared/tests/CRT 3 Excel data` -
  `Assets/Data` is the 4.0 tree since 2026-11-22 (above, "Content").
- **A 4.0 draft** is its board's folder laid out like the tree: `board.json` (the complete board, the
  published KiCad files included), `Files/` holding only bytes the tree lacks, `.crt-draft.json` naming
  the board by its board file, `.crt-base.json` as a BoardDocument. Seeding copies the published board
  file and NO bytes (`DraftSeeder`). **A newly picked file lies in the draft folder under its name and
  leaves it only once a write has listed it** (`DraftFiles.ListFor` copies it into the store,
  `RemoveArrived` after the write) - moved first, a failed write would orphan it. **Only a name that
  resolves INSIDE the draft folder, through no linked folder, is such a file** (`DraftFiles.TryArrivedPath`,
  asked by `DraftFileResolver` too; code review, 2026-10-25): the file is DELETED from where it lay,
  and a File cell holding a full path, or "../", had the user's own file deleted at the next save. Folders named
  `.crt-*` are CRT's (`DraftFolderLayout.IsInBookkeepingFolder`) - never the contributor's work, never
  a reason to keep a draft. The fingerprint is the board file's CONTENT plus the folder's other files
  ("v2:"). Retirement compares stored bytes with the tree's store and arrived files with the published
  board's file of that name - **stored bytes the draft's board file does not list are no work**, while
  a draft that lost its board file counts them all. **The draft held in memory keeps the bytes of every
  file it has seen listed** (`DraftFileMemory`, code review 2026-10-26): its history holds rows, not the
  list, and a save dropped a removed row's file and deleted its bytes, so Undo brought the row back
  citing nothing; a cited name the list lost takes the remembered entry (never a KiCad file), and the
  next run's first save tidies. A listed name is looked up as `BoardFileNames.Normalise` spells it -
  kept by its own spelling ("KiCad data/./x"), it was never found and went with its bytes at the next
  save. "Bring my draft up to date" merges the file lists three ways
  (`DraftRebaseFiles`): a file the contributor replaced is theirs AND so are the rows citing it.
- **Excel-era drafts are converted, not read**: `DraftConversion` converts one IN PLACE (names agree
  with the published board's - same bytes, or the base's bytes at that path for a replaced file - the
  old draft kept whole in `.crt-pre-4.0/`, an interrupted run resumes, an odd draft converted with
  notes), and `DraftFolderImport` runs it on an Excel-era folder put into Drafts/ by hand (a 4.0
  folder only gets its marker). **The board file moves in LAST, so an EMPTY `.crt-converting` beside it is a conversion done**
  whose folder could not be taken away (`IsHalfWay`; code review, 2026-12-07: read as half-way, the next launch built the draft
  again over a run's edits); one with anything in it is built again. The base's checksums are UPPER-case hex, the 4.0 files' lower-case.
  Tests make Excel-era drafts with `LegacyDrafts` (CRT.Data.Tests), 3.1.0's seeder.
- **A user's own scope models** (rows added to their copy of the main Excel file) are found by
  `OwnOscilloscopeModels`; a published model they changed is kept as "<model> (my version)".
- **What 3.x left is taken over at every launch** (`LocalDataMigration`, run by
  `DraftManager.ImportHandPlacedFolders` before its import): every Excel-era draft is converted (one
  that cannot be yet is tried again next start); every board a 3.x "_UserContribution" workbook
  listed is copied into Drafts/ ONCE (`.crt-carried-from-3x.json` in the drafts folder - a discarded
  one never comes back), through a `.crt-` folder the import's walk skips, for the import to take in
  as a new board; a board the main file lists, or one with a draft folder, is left. The user's own
  scope models live in `Classic-Repair-Toolbox.own-oscilloscopes.json` beside the settings
  (`OwnOscilloscopeFile`), made ONCE from 3.x's main workbook (even empty) and listed after the
  published models - **never while that workbook cannot be opened** (held by another program, or
  broken: code review, 2026-10-25 - the empty file stopped every later search), then it is looked
  for again at the next start. 3.x's data folder is only read. Settings are keyed by board NAMES and receipts by
  board ID, so neither needs remapping; a remembered schematic image whose file is not found falls
  back to its name (`SchematicRenameLog.Resolver`). A test's `DataManager.LoadFrom` reads neither the
  3.x folder nor the own-models file.
- **The server publishes by NAME** (2026-10-25). A submitted file's `Path` is the board's name for it
  ("Images/sheet1.png"), never a tree path; the server decides where its bytes lie. `PublishPlan`
  stores each file once (`PlannedFile.StoredPath`, "Files/<ab>/<sha256>.<ext>"; bytes the tree already
  holds are `UnchangedFiles`), and `PublishExecutor` writes the stored files, THEN the board file
  (`BoardDocumentMapping.ToDocument`, keeping the published file's unknown fields), THEN the main
  file's row - a board file never names bytes that are not there. `PublishedBoardFiles` reads a
  published board's names; `PublishedTreeProbe.For(root, board)` is a view of ONE board. A submission
  takes bytes the tree stores by CHECKSUM, whatever name they were published under. **An approval reads
  the published board file ONCE** (`PublishedBoardRead`, handed to the plan, the removals, the summary,
  the rename log and the executor; code review, 2026-10-26 - some five parses under the publish lock).
- **Nothing is shared in the 4.0 tree**: a file is a board's own by name, and bytes another board
  lists too are stored once for both. So `TouchesSharedFiles` is always false (an older row's flag is
  cleared at its approval) and no publish needs two approvals; `ApprovalRules` stays for the record.
- **What a publish, a promotion, a push-back or a deletion removes is a STORED file no board of
  that tree lists afterwards** (`DataTreeUsage`'s JSON branch, `AutomaticRemovalScope.IsStoredFile`) -
  bytes another board lists always stay; a board's folder holds only its board file. The list matched
  is of stored paths (`FileRemovalPreview.Files`); people read each by the board's name for it
  (`FileRemovalPreview.Names`, `NameOf`). A replaced file's earlier bytes are removed under the very
  name it keeps - the Maintainer tab counts and words that as the replacement, not as a file nothing
  uses (`FileRemovalWording.Unused`). Every entry fetched from a tree carries where its bytes lie
  (`BoardFileEntry.TreePath`/`PlaceInTree`, `BoardTableAnswer.FilePlaces`, `ProductionPlanAnswer
  .FileNames`) - the public data is laid out by checksum.
- **A picked file is filed under the board's own names** (2026-10-25, the component editor's "File
  location"; since slice 3c the component pane, `ComponentPaneFileNames`): the folder every converted
  board keeps that kind of file in (`ContributionFileLocations.DefaultFolderFor`) - never the data or
  drafts tree's folders, which in 4.0 are the store's checksum folders and CRT's bookkeeping. A name
  under `Files/` or `.crt-` is never listed by a draft write (`DraftFiles`), so a file filed there was
  copied in and lost. The drafts flow's words name no Excel: the lock-file check stays, worded "open in
  another program".
- **EVERY PRE-RELEASE TALKS TO A TEST INSTANCE OF THE SERVICE, EVERY RELEASE TO THE LIVE ONE, BY ITS
  VERSION** (owner decisions, 2026-10-25: "We need the test server"; 2026-11-09: "if the
  <InformationalVersion> is not a 'real' version, then the application will refer to the
  'crt-server-test' ... If it is a real version, then it should refer to the 'crt-server'";
  `ContributionServer.RootUrlFor` - no "-" before any "+" is a release; no version at all is not):
  its own program folder, settings, database (`crt_review_test`) and port (5198), at
  `https://classic-repair-toolbox.dk/crt-test/api/`, with a shipped unit of its own
  (`crt-server-test.service` - every line the live unit's but the five naming the instance,
  `TestInstanceUnitTests`); set up as INSTALLING.md's "A test instance for pre-releases". **Nothing is
  set back by hand on release day** - `AppConfig.ContributionServerRootUrl` is a PROPERTY over the
  version (a static field declared above `AppDisplayVersionString` would read it as null, and every
  release would talk to the test instance; `ContributionServerTests`). **AND EVERY PRE-RELEASE READS THE
  TEST INSTANCE'S DATA** (owner decision, 2026-11-09: "we need to have a new data source for the test
  server, so it does not mix data with the real server"; asked, the pre-releases read "The test
  server's"): the test instance publishes into `app-data-v4-test-BETA` and `app-data-v4-test` - copies of
  the 4.0 trees, each manifest's addresses rewritten (INSTALLING.md, "Setting it up, once" and "Moving it
  to trees of its own") - and a pre-release's manifest is there (`ContributionServer.ChecksumsUrlFor`,
  `AppConfig.LiveDataRootUrl`/`TestDataRootUrl`, properties for the same reason), its BETA source the
  test BETA tree. Its unit can write those two and nothing of the live service's (`TestInstanceUnitTests`).
  So nothing is moved on release day, and the test instance stays after it. The local "Data" folder is
  shared, as the BETA source shares it: a release launched after a pre-release syncs it back by its manifest,
  as switching the BETA source does. **Only feedback stays on the live service** (`CrtServerRootUrl` - the
  project owner's mail): submissions, the Maintainer tab, the health check, the data **and since 2026-12-14 the
  usage statistics, the check-in and the board views** (owner decision: "Send pre-release check-ins and board
  views to the test server" - `ContributionServer.CheckInUrlFor`/`BoardViewsUrlFor`; until then a pre-release
  counted on the live service, which it can be ahead of - CRT 4.1's anonymous check-in reached a live service
  still storing addresses) use the test instance's, so **a pre-release's use is not on the Fun facts page**,
  which reads the live database - the "Configuration" tab says so in a pre-release
  (`ContributionServer.UsageStatisticsNote`), and the test instance's database needs a `crt_update` of its
  own (INSTALLING.md). What CRT remembers of a service is kept per service (`ContributionServer.FileNameFor`:
  `maintainer-session-test.json`, `submissions-test.json`, `board-views-test.json`; the check-in's day and day
  number under `...Test` names in the settings, `UserSettings.CheckInsGoToTestServer` - one set for both, a
  pre-release's check-in stopped the release's that day) - shared with the files a release reads, a
  pre-release would send the live token to the test instance and forget it on the 401. The sign-in screen and the Submit dialog say it is the test server,
  in words naming no version of CRT.
- **THE SERVER UPDATES ITSELF FROM GITHUB** (owner request, 2026-11-09: "The goal would be for me to not
  manually update this ... This should of course be as secure as possible"; owner decisions the same
  day: proven by "GitHub attestations", and "the REAL version should work on a release ... But ALPHA/BETA
  works on commit", "can it then update every minute?"; server 10.3.0; `server/src/CRT.Server/Handlers/Updates/`,
  INSTALLING.md "Automatic updates from GitHub"). **Two channels:** the LIVE service ("releases") installs
  the server build a real CRT release carries - the release workflow's `build-server` job; the TEST
  instance ("main") the build of every push to main whose tests passed - the push workflow's
  `server-build-of-main` job, which puts it on the release of its SERVER VERSION in a public repository of
  its own, **`HovKlan-DH/CRT-Server`** (owner request, 2026-11-11: the standing pre-release `crt-server-main`
  in CRT's repository "will polute the list" - gone since server 10.4.2; `.github/workflows/crt-server-publish-main.sh`:
  a new version's release made as a draft, its files put on it, then published as the newest; an existing one's
  files replaced, the pointer last), with the secret `CRT_SERVER_REPO_TOKEN` (a fine-grained token, Contents
  write on CRT-Server alone). **Its release notes are that version's section of
  [server/src/CRT.Server/RELEASE-NOTES.md](../server/src/CRT.Server/RELEASE-NOTES.md)** - one-liners in CHANGELOG.md's shape
  (owner request, 2026-11-11: VERSION.md's row as notes was "very hard to read"), with the bump and API revision
  from VERSION.md under them (`crt-server-release-notes.py`, rewritten at every push of the version). **CRT-Server's README is kept in that repository alone** (no copy
  here): it says what the builds are and that nobody needs them. Both build through ONE composite action,
  `.github/actions/crt-server-build` (publish, `crt-server-release.json` inside - server and CRT version,
  commit, pre-release - pack, `actions/attest-build-provenance`, and the pointer
  `crt-server-linux-x64.json` - tag, server version, commit, SHA-256). **On the box** `CRT.Server
  update-server`, run EVERY MINUTE (a minute after the last look ended - `OnUnitInactiveSec=1min`) by
  `crt-server-update.timer` / `crt-server-test-update.timer` as the user `crt-deploy` - not in `crt-data`,
  so it cannot read the settings - reads its channel's POINTER (`ServerReleaseFeed.PointerUrlFor`:
  `releases/latest/download/...` of CRT's repository - a pre-release is never "latest" - or of CRT-Server's, where
  a pointer's tag must equal its server version; the attestation names CRT's repository whichever one the bytes came from;
  release downloads, which GitHub's API limit of 60 an hour without a login does not count) and downloads
  only a build it has not looked at and that says it is newer - a commit leaving the server's version as
  it was costs one small file. **The pointer is not proven and decides only whether to download**; it must
  name its own channel's release (`ServerBuildPointer.Read`), the build must have its checksum (main's files
  are replaced at every push - one replaced mid-download is retried next minute). **The trust is fixed in
  code, never a setting** (`ServerReleaseFeed.SignerWorkflowFor`, `ServerUpdateHost.VerifyArguments`, held by
  `ServerUpdateCommandTests`): `gh attestation verify` with the bundle, offline from GitHub and with no
  login, pinned to `HovKlan-DH/Classic-Repair-Toolbox`, the CHANNEL'S workflow (`build-and-release.yml` for
  live, `build-and-unittest.yml` for test), `refs/heads/main` and a GitHub-hosted runner - **so both jobs
  must stay in those files, on `ubuntu-latest`, and releases are run from main**; the version and
  pre-release read from INSIDE the attested build, never a release's flag. Never backwards, never a
  pre-release's build on the live service, never a build that failed before (`--retry-failed`); a held
  build is retried every minute from disk; a look saying again what the last said writes nothing to the
  journal. Layout: `<instance>/releases/<version>/`, `releases/current` switched by rename,
  `app -> releases/current` so the units stay, settings in `<instance>/settings/` linked into each build,
  `releases/update-status.json` (`ServerUpdateStatus`) which the service reads beside the build it runs and
  answers in `GET /api/review/server-status`'s `updates` (CRT.Data's `ServerUpdatesAnswer`), shown under
  Account > "Server version" (`ServerVersionDisplay`). After the restart `/api/health` must answer the new
  version within two minutes, else the build before goes back. **A build shipping a changed systemd unit,
  timer or the polkit rule (`50-crt-server-update.rules`, restart of the two services only) is HELD** until
  the installed copy matches or `system-files-installed` is put in its folder - a change to any of those
  files is a step for the project owner, said in VERSION.md. **The updater reads the installed copy as
  `crt-deploy`, so a unit is installed `install -m 0644`, never `cp`** (2026-11-09: cp gave it the build's
  0640, and 10.3.1 stayed held with its unit in place); the polkit folder is root's, so a changed rule
  always needs the marker. The held status says the commands (`ServerUpdater.HeldForSystemFiles`). **A folder the
  updater makes gets its mode IN THE MKDIR, never after** (`ServerArchive`; 2026-11-09): Linux takes the setgid bit
  off a folder re-moded by a user outside its group, which `crt-deploy` always is, so 10.3.1's files came in
  `crt-deploy`'s group and the service died on its runtimeconfig (exit 147) - `ServerArchiveTests` holds it by the
  source, as no test user is outside its own group. The decisions are `ServerUpdater`'s against
  `IServerUpdateHost` (tests: a fake host, virtual time); `ServerUpdateHost` is the thin Linux part.
- **Step 1's foundation, `DraftSession`** (2026-10-25, CRT.Data - used by the Contribute tab's table and,
  through `DraftEdits`, by every other draft editor since the same day): a
  draft held once in memory for every editor. `Apply(description, transform, origin)` edits it in
  memory and raises `Changed`; ONE history for every editor (`Undo`/`Redo`, whole-content snapshots,
  `MaxSteps`); it saves itself - the host's timer asks `IsSaveDue` (a second after the last change)
  and calls `Save` off the UI thread; "saved" is by content, so undoing back to the file's is Saved; a
  file changed outside is never written over unasked (`ChangedOnDisk`, then `ReloadFromFile` - an
  undoable step - or `Save(overwriteOutsideChange)`); a change made during a save stays pending. One
  per draft FOLDER (`DraftSessions`), its board file read OUTSIDE the lock - the UI thread's save timer waits
  on it, code review 2026-11-02 - and read again when a `Close` came meanwhile. What follows an edit is `DraftEditRules`, shared with
  `DraftWorkbookStore.EditCore` - never a second copy; an edit that knows its schematic renames only
  once it sees the draft hands them in with it (`ApplyWithFollow`). **`ChangeComing` is raised before
  every change, on the UI thread** (an edit, undo, redo, take-back, the file read again,
  `CollectHeldChanges`) so whoever holds a change hands it over first; `TakeBack(origin)` removes an
  editor's step when its save failed - the latest, or one with steps after it by a three-way merge
  (`TakeBackEarlier`, the later snapshots rewritten) - not redoable, and also when a change handed
  over as the take-back is said becomes the latest (code review, 2026-10-26); `Save(evenUnchanged)` writes the file
  anyway, to take in new files; `WriteFileDirectly` runs a write that is more than the content under
  the session's lock (saved first - else `DraftNotSavedException` - the file read back after).
  **Asking whether the file changed looks at its stamp first** (`FileMoved`): once seen unchanged with
  a SETTLED stamp, the same stamp is the same file and the board file is not hashed again - it was, on
  the UI thread, at every switch to the Contribute tab and every component opened. **And never while a
  write of its own runs** (another thread holds `thisWriting`: no answer, the next ask judges; code
  review, 2026-10-26 - its own save, not yet taken as its own, was read back as an outside change).
- **CRT 4.0's new component data** (step 2's first slice, 2026-10-25): a component's `Package`, a
  scope baseline's `MachineState`, and two sheets of their own after the
  component sheets - "Component pins" (`ComponentPinEntry`: label, region, pin, name, direction) and
  "Component replacements" (`ComponentReplacementEntry`: label, region, part number, kind, note - one
  `Note` of several lines since 2026-11-01, owner request, when a baseline's "where it comes from" went
  too; server 8.0.0; its part number reads "Replacement part" in the pane since 2026-11-06 - owner request: it may be a technical
  number or a friendly name - the stored column keeping its name). **Stored as WORDS, not codes** (`ComponentVocabulary` - rewording one changes the
  published data). A board file writes each new row field only when filled, so a board without them
  keeps its rows line for line. **A submission that does not carry the two lists keeps the published
  ones** (`SubmissionRows.ComponentPins` null - `PublishMerge`); an empty list is "none". Every rule
  about them is a table WARNING (`BoardDataChecks.CheckCrt4Data`; the short description's limit is
  `ComponentVocabulary.ShortDescriptionLimit`, 50 since 2026-11-03: of the 539 published the longest is 118, and the 14 over 50 are repair notes). A deleted component - pane or table - takes its
  pins and replacements, a regional variant only its region's. **Every hand-made BoardData that
  carries the board's sections names EVERY property** (`BoardDataCaptionTests
  .Every_copy_of_a_board_names_every_section`) - a section a copy leaves out is dropped silently. The
  board-level "how the baselines were measured" is NOT a field: it is the board's "Scope measurements"
  files (owner decision, 2026-10-26; `ScopeMeasurementFiles`). The popup and the Overview tab show the
  new data since slice 3c (`ComponentPopupContent`, `OverviewHtmlBuilder.BuildRows`).
- **A BASELINE'S RECORDING** (the deep capture plan's phase 2, 2026-12-02; owner decisions, 2026-12-01: no stored picture for a new
  capture - "this should be calculated from the data" - and downloading them opt-out; CRT.Data's `OscilloscopeRecording`): an optional
  `Recording` on a "Component images" row (`recording` in the board file, written only when filled) naming a file of the board, `.crtrec` -
  every point the oscilloscope measured, lossless, some 240 KB for 1.4 million. **What a file says is never trusted**: its head is checked
  before anything is stored, its points decoded exactly as many as it says and refused by their checksum. A baseline needs an image OR a
  recording (`ComponentImageKinds.ImageSourceOf`); another image chosen for a row takes its recording with it, as that was of the capture
  before. **THE MANIFESTS LIST NONE** (`DataChecksumManifest.Scan`): CRT 4.0 downloads every file its manifest lists and has no opt-out -
  CRT 4.1 finds them by the board files (`RecordingDownloads`, `DataManager.SyncRecordingsAsync`, "Download oscilloscope recordings") - never those a
  draft's own store holds (`NotHeldIn`: each was a 404 at every check, and listed as a problem). **So
  a recording need not be on this computer**: one its board lists is Found (`DiskFileLookup`), is submitted by its listed checksum
  (`SubmissionClient.HashFilesAsync`), leaves no board without data, and keeps no published draft waiting (`DraftRetirement`) - a new place
  that needs a file's bytes must not refuse for a recording's. **API REVISION 3 IS FOR THEM** (owner
  decision, 2026-12-02): CRT 4.0's rows carry none, and a submission is the board's whole intended state - so it is told to update rather
  than take every recording off a board it changes. Recordings are for EVERYBODY to download (owner decision, same day).
- **A BASELINE'S PICTURE IS DRAWN FROM ITS RECORDING WHERE THAT IS ON THIS COMPUTER, ELSE FROM ITS SCREEN IN THE BOARD'S DEEP CAPTURE
  SCREENS, ELSE ITS IMAGE IS SHOWN, IF ANY** (owner decision, 2026-12-01; `RecordingPicture`, the ONE rule - `PathOf`, `IsDrawn` - the pane's thumbnails, the component
  info window, the capture window; drawn into plain pixels on any thread by `RecordingStill`, dark in both themes as a scope's screen is,
  `ScopeScreenColors`). A baseline is known by its image's file, else its recording's (`ComponentImageKinds.ImageSourceOf`, in
  `BaselineRunPins` too) - code asking `File` alone takes a baseline with only a recording for one with no image.
- **A BOARD'S DEEP CAPTURES' SCREENS ARE ONE JSON FILE, DOWNLOADED BY EVERYBODY** (owner requests, 2026-12-08: "make the data used for the
  baseline image as a hard requirement to download? ... it should not be possible to change T/DIV etc. in this case, as it does not have more
  data to show. But it must be visuzlied also in the "Deep capture" badge"; asked, "Locked virtual scope" and "Deep capture - not
  downloaded"; then "one JSON file per board for these deep captures without the full data" - a `.crtscreen` file per capture for a few
  hours that day; CRT.Data's `RecordingScreen`, CRT.App's `RecordingScreens`): `Scope baseline/Deep capture screens.json`
  (`RecordingScreen.FileName`), an entry a line - a capture's recording and view (a row's "Thumbnail view"), its screen's settings and
  readings readable, and the trace in 1,600 columns (least and most code each) Deflate-packed as one line of base64url - some 3 KB a capture
  where its recording is 200-350 KB (measured on the owner's 41 captures), which the manifest LISTS, as a recording it does not, so CRT 4.0
  downloads it too. **The same screens are always the same bytes** (`RecordingScreen.Write`: sorted by `KeyOf`, "\n", no BOM). **An entry is
  found by its recording and view** (`RecordingScreen.Find`, `KeyOf` - the name as a board compares names, the view trimmed), so a view
  set since has none there until the file is made again: a baseline with a recording names the file in its `RecordingScreen` (kept by
  `ComponentImageEntry.With` while the row has a recording, which keeps the file with the board as every file a row names is kept), and
  `RecordingPicture.PathOf` takes the file only while it HOLDS the row's screen (`RecordingScreens.Holds` - the file read once while it
  stays as it was, `ReadFile`), else the image. A cache of pictures keyed by a file keys the screens file by the capture too (`KeyOf`).
  It is `[NoChangeOfItsOwn]`: `BoardDataDiffer`, the table's cells (`NoChangeOfItsOwnColumns`) and `ReviewSummary` pass it over, and the
  file made anew is no work of the contributor's (`DraftChangeSummary`, `DraftStatusReader.ChangedListedFiles`) nor any component's
  (`ComponentRevert.FilesOf` - "Undo changes to" never puts it back from under the others). **Made only before Submit**
  (`TabDrafts.MakeRecordingScreensAsync`, after the credit): each recording and view of the draft's baselines once - the draft's file's
  entry, else the published board's (a draft brought up to an update with captures of somebody else's), else drawn from its recording here,
  off the UI thread, from `ReplayView.OfPicture`'s view - written, copied in under its name only when its bytes differ, and each baseline
  naming it while it holds its screen, else nothing, as ONE step (`DraftStepWording.DeepCapturePictures`; a file changed under the name the
  rows name already is taken in by a write of the draft as it is). **Read back as a capture of its own** - two points a column, the way
  the trace runs - with the view that draws that very screen (`RecordingScreens.Of`), so `RecordingStill` and `VirtualScopeView` draw it as
  they draw a recording (`RecordingScreensTests`: within 1% of the pixels). **In the component info window a deep capture whose recording is
  not here reads "Deep capture - not downloaded"** (`ComponentPopupContent.DeepCaptureNotDownloadedKind`) and its screen stands LOCKED in
  the image's place (`ScopeReplayPanel.ShowStill`, `VirtualScopeView.IsLocked`: controls greyed out with no arrows, nothing taking the
  pointer, the wheel the window's, no buttons, nothing sent to the oscilloscope). The server takes that one `.json` by its name and reads
  it WHOLE (`SubmissionContentRules.MatchesWholeFile`: at most 4 MiB, 2,000 entries, no capture twice, every trace unpacked to exactly its
  columns) - **as its raw bytes, by CRT's own reader, never decoded first** (code review loop, 2026-12-09, Security: a byte order mark
  dropped and invalid UTF-8 replaced let a file every CRT refuses through; `BlobStore.OpenRead`, a KiCad file decoded inside), the error `recording.type` for another file in its column and `recording.elsewhere` for it in another, **never that a screen is
  a picture of its recording** - it reads no recording; server 23.1.0. A published deep capture gets one only when somebody with its
  recording submits the board again.
- **DEEP CAPTURE IS EVERYBODY'S** (owner request, 2026-12-03: "please do enable this functionality for all" - the administrator's alone,
  with the padlock, for a day), there while the model connected has its "Deep capture" values AND "Test deep capture" has passed on it as it
  is (`IBaselineScope.DeepCapture`, `TabOscilloscope.MeasuredOn`, below), and proven on a
  Rigol DS2202A only: no scope is recognised by its model and no value is filled in from it (owner decisions - "error prone"). **THE VALUES
  ARE HELPED WITH INSTEAD** (owner request, the same day: "explain in more details what is expected ... so it does not become a bottleneck"):
  a section of their own in the model editor, each saying what it is in a line and the rest behind its "Learn more" (the Wiki's
  `Oscilloscope-model`, above), "Try it" only SAYING what the scope answers (`DeepValueTrial`, put back as found), "Test deep capture" trying
  them together. **"Force trigger" is a command** as the others (owner request, the same day), "Y-axis divisions" a value of its own
  ("Divisions down the screen" until 2026-12-04 - owner request), 8 without it (`ScreenDivisionsDown`: the R&S MXO 4, one of the published
  models, has 10). **THE DIVISIONS ACROSS AND THE READ SPEED ARE NO VALUES: "Test deep capture" MEASURES THEM, AND MUST HAVE PASSED**
  (owner request, 2026-12-05: "I do not understand the value for the user to provide this, when it can be measured, and then it will use
  that ... use the speed value from the test, that should be mandatory to pass, before "Deep capture" can be run"; asked, "Read speed +
  X-axis"; "X-axis divisions" and "Read speed" were values from 2026-12-03 until then): what it measured is kept per model ON THIS COMPUTER
  (`DeepCaptureTestPass` in `UserSettings.DeepCaptureTestsPassed`, by vendor and model, with a checksum of every value of the model - a value
  changed since, the pass no longer counts and the test is asked for again; renamed with the model, `MoveDeepCaptureTestPassed`), and a deep
  capture is offered only with such a pass (`DeepMemoryProfile.Read(..., measured, ...)`). A model sent in with either is refused (server
  22.0.0). **NO COMMAND IS CRT'S OWN - EVERY ONE IS A VALUE OF THE MODEL, WITH "Try it"** (owner request,
  2026-12-04: "do not use any builtin commands. Everything must be available for the user, so we can get their scopes supported for this deep
  capture"; asked how far, "Every command"): the live screen, a deep capture, "Test deep capture", "Try it" and all they put back take their
  commands from `ScopeCommands` - the model's - and the 32 only a deep capture sends are `DeepCaptureCommands.All`. **THE EDITOR IS TWO FRAMED
  PARTS** (owner request, 2026-12-05: "the "normal" scope commands are at top, because this may be what most people want to focus on, and then
  only a few hardcore wants to tackle the commands for the deep scan"; `ScopeModelFields.GroupOf`, `Border.ModelGroup`): "Oscilloscope" - its
  settings, the 16 commands every published model has (what the numpad keys, synchronizing and a screen capture send) and the steps, "Run full
  test suite" at its foot - then "Deep capture" - "Values", "Trigger commands" and "Capture commands", "Test deep capture" at its foot. **Every
  command only a deep capture sends is in ITS part** (asked, "Into Deep capture"): "Force trigger", the twelve trigger-type values and the four
  trigger-channel ones are "Trigger commands" (`ScopeModelFieldKind.DeepCaptureTrigger`) - which reverses where the owner had put the first
  two (2026-12-03 among the commands, 2026-12-04 after "Set trigger level"), as the editor had no part of its own for a deep capture then;
  "Run full test suite" still tries "Force trigger" and the trigger types. Each part's title, heading and value is a section of the Wiki page
  (`ScopeGroup`/`DeepCaptureGroup`, `HeadingOf`). Only the ANSWERS are read in code, one maker's way at a time (`WaveformFamily`, below):
  each turned into what Rigol's DS and MSO series give - the preamble, "TD"/"WAIT"/"RUN"/"AUTO"/"STOP", `RigolPulseWhen`'s words, a channel
  as "CHAN1" - which is all that anything past the family reads.
  **An empty value is a command the model lacks**: a deep capture is offered only once each of `DeepCaptureCommands.Required` has one
  (`ScopeModelFields.DeepMemoryOf` says "Fill in the commands ..." by the editor's labels), and what it does without - forcing a trigger, the
  pulse, the trigger types and channel, the trigger level set, channel 1's offset set and coupling, the counter - is passed over quietly. **A set
  back command** ("Set memory depth", "Set waveform mode", ...) has `{0}` where the scope's own answer goes (`ScopeCommands.Setting`, put back by
  `ScopePutBack`), and its "Try it" sets the answer read; a command setting the waveform reader is tried, read and set back; a trigger's "on
  channel 1" only where it looks at channel 1 already (`ScopeCommandTrial`). "Run full test suite" leaves the deep capture's commands to "Test
  deep capture" and their own "Try it" (`FullCommandPaletteExecutionOrder`). **A maker's commands are WRITTEN INTO THE MODEL, never sent from
  code** (`WaveformFamily.Commands`; Rigol's `RigolDsCommands`, from the DS2000A and DS1000Z guides): into every empty box as its way of
  reading is chosen in the editor, and in the place of every OTHER MAKER'S command (`FillFamilysCommands`, `WaveformFamily.FilledInPlaceOf`;
  code reviews, 2026-12-23: a published Rigol copied and chosen as Siglent's kept Rigol's) - a command is a maker's own where its list
  has it, or a published model read that way (`WaveformFamily.Has`), capitals aside but never the ":" it starts with; of the way chosen
  before, or - the model naming none, "No deep capture" picked whenever - of any known maker. What is no maker's was typed, and stays. **So
  a maker's list has EVERY command of the "Oscilloscope" part, and every one a published model of it has** - what it lacks is emptied, and
  an empty "Screen picture" ends the session (`WaveformFamilyTests`, `OscilloscopeModelsShippedDataTests`). And Rigol's ONCE
  at launch into a model of the user's own read as Rigol DS that has none of the commands 4.1 added (`FilledOnce`, in
  `DataManager.LoadOwnScopeModels` - the own-models file written). **THE NINE PUBLISHED RIGOL MODELS CARRY THEIR DEEP CAPTURE VALUES IN THE
  MAIN FILE** (owner request, 2026-12-20: "investigate the required "deep capture" commands for all the other oscilloscopes ... add it and it
  then needs to be validated by a user having this scope"), typed from Rigol's programming guides: the DS2000A and MSO2000A as
  `RigolDsCommands`; the DS1000Z and MSO1000Z with ONE pulse width command for longer and shorter alike (`:TRIGger:PULSe:WIDTh` - UWIDth and
  LWIDth are its "between" limits there); the DHO800, DHO900, DHO1000, DHO4000 and MHO900 with NO pulse values (they say a pulse as GRE or
  LESS with a polarity of its own, which `RigolPulseWhen` cannot read), `:TRIGger:EDGE:...` and `:TIMebase:MAIN:OFFSet?` as their guides write
  them, and read by a way of their own, `RigolDhoFamily`, since 2026-12-23 (below). **Depths only up to about a million points, and never an option's**: `PinDepth` takes the deepest it reads in 12 s with no cap, a
  collection takes 4 million points, and "Test deep capture" fails on a listed depth the scope refuses. Only the DS2000A's were tried on a
  scope - "Test deep capture", passed on each user's own, is the proof. **EVERY OTHER PUBLISHED MODEL HAS ONE TOO, EACH MAKER READ ITS OWN WAY** (owner request, 2026-12-20: "I do want to support all scopes in the
  list so do what you need to support this - then I will find people who can test this, once implemented"): a model's "How CRT reads its
  points" names a `WaveformFamily` (`WaveformFamilies.Known` - "Rigol DS", "Rigol DHO", "Keysight InfiniiVision", "Rohde & Schwarz RTA",
  "Rohde & Schwarz MXO", "Siglent", "Siglent older series"; a model naming none, or one this CRT does not know, is read as answers come,
  Rigol DS's way).
  **A family is ONLY how answers are read and how a value CRT works out is written - never a command sent**: `Read` turns every answer CRT
  interprets into Rigol's words and numbers, so the live screen, a deep capture, "Test deep capture" and "Try it" read ONE way past it
  (`ScopeAnswers`: an echoed header taken off, a number read with its unit, a scale handed on as Rigol's ten numbers); `Write` is its inverse
  for a depth, an offset, a level, a width; a value's QUESTIONS ARE ASKED EACH ON ITS OWN and their answers joined by ";" (`QuestionsOf`,
  `AskAsync` - split only at a ";" before ":" or "*", Siglent's older series at every ";"), by the "Oscilloscope" tab's own palettes too
  (`ExecutePaletteAsync`), so a state a scope says in three registers is ONE value of the model; `PointsAsync` hands back one unsigned byte
  a point whatever the scope sends (Siglent's signed bytes, the MXO 4's volts); and its traits say what a capture does differently -
  `SetsDepth` (Keysight picks its own; `ScopeCommands.SetsDepth` is false too for a model of Siglent's older series with no depth commands,
  the SDS1000CML+'s), `ReadsInParts` (Keysight, the RTA4000 and Siglent's older series send the memory whole - "Test deep capture" then
  times the whole read), `SweepSetsRunning` (Siglent: running is a trigger mode, so the put-back sends no "Run" after it - and what makes it
  run once more is the sweep FOUND, `ScopeCommands.RunAgain`, never "Run"), `ScreenIsTheRecord` (the MXO 4 has no screen's points: its
  record is kept short while the live screen is read), `ScreenIsThinnedRecord` (both Siglents: the live screen's settings are read anew once a
  round's capture has changed the record, `VirtualScopeReader.ForgetSettings`), `TriggeredIsSeenOnce` (Keysight's trigger event register is
  cleared by reading - and keeps the triggers from before a capture, so the scope is stopped and asked once before it is armed, or no trigger
  is forced on a steady pin), `SetsTriggerChannel` (Siglent's older series name channel 1 in the trigger type itself: "Try it" and the suite
  set a type only with the trigger on channel 1 already, `ScopeTriggerTypes.MovesChannel`), `StatusLookEvery`, `CodesPerDivision`,
  `Required`, and since the code review of 2026-12-23 `DepthMayBeItsOwn`, `ScaleCountsTheRange`, `MemoryIsItsDepth`, `IsDepthBack` and
  `Otherwise` (below). **EVERY VALUE SENT GOES THROUGH `ScopeCommands.Fill`**, the palettes' too - never text put together beside it, or it is sent
  without the family's `Write`. **The live screen's put-back is what it found FIRST**, kept over a session dropped and opened again until it
  has gone back (`TabOscilloscope.thisLivePutBack`): what a second session finds is what CRT set on the first. (Code review, 2026-12-20.) What each maker's scope
  does differently, and what its guide leaves open for whoever tries it, is its family's header comment. **ONLY "Rigol DS" IS TRIED ON A
  SCOPE**: the others are written from the makers' programming guides and held to a simulated scope typed FROM THE GUIDE, never from CRT's
  reading of it (the tests' `SimulatedRigolDho`, `SimulatedKeysight`, `SimulatedRohdeSchwarzRta`, `SimulatedRohdeSchwarzMxo`,
  `SimulatedSiglent`, `SimulatedSiglentOlder`, over `SimulatedScope`) - a person's "Test deep capture" is their proof, its "Copy results" what a fix starts
  from. **A new family** goes in `WaveformFamilies.Known`, gets a simulated scope and a test file of its own, a case in
  `OscilloscopeModelsShippedDataTests.SimulatedFor` and its row in the Wiki's "How CRT reads its points"; `WaveformFamilyTests` holds every
  family to what they share (found by its name, its own commands every one it cannot do without, filling never over a value typed).
  **The 25 rows**: each model its own, its family's commands filled into the empty values, its depths, fastest sample rate and points a
  read from its guide and data sheet; a published command REPLACED only where the family must read its answer or the guide has no such
  command - "Trigger state" on all 25, the RTA4000's and MXO 4's trigger mode and level, the newer Siglent series' trigger mode, stop,
  single, run and clear statistics, the older series' trigger level and volts per division. CRT 4.0 reads the same rows, and sends a value
  of several questions as one line.
  **THE SECOND OPINION ON THEM ALL** (owner request, 2026-12-23: "take a relook at all the commands for the "deep capture", except for the
  Rigol DS2202 ... to get a second opinion", then "Yes, fix all of it" - 97 values on 32 models, and code): **the DHO and MHO** say their
  memory depth in a spelling they do not take back ("1.0000E+05", measured on a DHO814), say a picked depth on AUTO, and may count the
  read range for the memory's points - so the depth is plain digits or "AUTO", and "Waveform from the memory" sets the range first.
  **A DEPTH A DHO ANSWERS MAY BE ITS OWN PICK, and nothing tells it from one that was set** (code review, 2026-12-23): so a capture sets
  the depth even where it is the one answered (`DepthMayBeItsOwn` - AUTO picks another as the time per division is turned between two
  pins), the range is set by the depth the scope HAS once the acquisition is done (`ScaleCountsTheRange`), a depth not taken back goes
  back as "AUTO" (`Otherwise` - the lists differ by series), and any depth but the capture's own is the scope's again - any at all where
  it was found on AUTO (`IsDepthBack` - "could not be put back" was said in red over a scope that was fine). A listed depth AUTO had
  picked is left as that fixed depth, and the put-back SAYS so (`SaidOfDepth`). **A value PUT BACK is written by `WriteBack`, one set by
  `Write`** (`ScopeCommands.FillBack`, `Setting`): a depth on neither the guides' lists nor the model's own is AUTO's pick only as one
  put back - typed, it is sent as its digits.
  **A DEPTH IS SET ONLY WHILE THE SCOPE RUNS, by a capture too** (code review, 2026-12-23): one found stopped is run first
  (`DeepMemoryReader.RunForTheDepthAsync`) and stopped again by the put-back, or it keeps the depth it had and says no error.
  **"Test deep capture" FAILS on a memory shorter than its depth** where the two are the same (`MemoryIsItsDepth`, Rigol's two ways): the
  screen's 1,000 points passed for the memory. The depth it is held to is the one the scope HAS as its memory is read
  (`DeepMemoryReader.DepthHeld`), so a depth not taken - another channel on - is said as that, never of "Waveform from the memory".
  **Siglent's series over 8 bits must be asked for WORDS**, and since the code review the family's own, the SDS2000X Plus (10 bits in its
  menu) and the SDS6000L are too - an 8-bit one takes both; which width the points come in, which byte comes first and how many codes a
  division are the DESCRIPTOR's to say (`SiglentFamily.PointsToCome`), never the model's value. **A block of words may ANNOUNCE ITS
  POINTS AND NOT ITS BYTES** (the SDS7000A and a few firmwares, measured by the scopehal project's driver): `IScopeClient
  .QueryBinaryBlockAsync(..., bytesOf, ...)` - **a wrapper round a connection implements that overload too**, as the interface's own
  answer to it reads bytes (`ScopeScpiClientTests`). Words of few codes a division (the SDS6000 family's 4 to 10.6) are read at 25.
  **Its screen and its memory are read with `:WAVeform:POINt 0`, all of the points** - a number another program left there cut the first
  block short, and the session was lost - and both ends of its read range go back as found.
  **Their "Run" is `:TRIGger:MODE AUTO`, never `:TRIGger:RUN`**, which names no mode and leaves a scope in the single one. **A screen's picture may come with NO "#" block round
  it** (every Siglent's - `ScopeScpiClient.ReadBinaryBlockAsync` ends a bare BMP or PNG by its own numbers, never trusting one over
  `MostBlockBytes`); **Keysight's lowest code is 1**, read as 0 for `ScreenClipping`, and its 0 is a HOLE, read as the point before it - a
  block of nothing else is a channel nothing was measured on, said so; **its screen's picture is asked for with its format**
  (`:DISPlay:DATA? PNG` - without one the older 6000 Series sends no picture); and **a step of a list with no unit is
  none** - five models' "0.5,1,2" volts never synchronized (`Every_step_of_time_and_volts_per_division_is_one_crt_reads`). Left as they
  are: Siglent's own table says the SDS1000CML+, DL+, 1000X and 2000X have no raw port (VXI-11 only), `FORCE_TRIGGER` is in no guide of
  the SDS1000X-E's, and `:SYST:ERR?` in none of Siglent's - for whoever has one to say.
  `OscilloscopeModelsShippedDataTests` holds the file: written as `DataTreeJson` writes it, every model with a deep capture, and "Test deep
  capture" passed on ITS MAKER'S simulated scope by the model's own commands, each handed on in the maker's spelling
  (`InItsMakersSpelling`). The owner copies the file into the live trees by hand, and rebuilds their manifests. A test's Rigol is `SimulatedRigol.Commands` - `RigolDsCommands.Filled`. **In "Capture from oscilloscope pin-by-pin"** (the "Virtual oscilloscope" try-out's place, phase 3 - `BaselineCaptureWindow.DeepCapture.cs`) it is there while
  `IBaselineScope.DeepCapture` is not null and "Deep capture" is chosen under "Capture as": in the virtual oscilloscope the scope LIVE
  beside the pin's current and active baseline, Enter capturing its memory, REPLAYED - the controls and keys turn the replay then, never
  the scope - and accepted as a recording with NO image. Without it "Deep capture" is greyed out and the page says what it needs
  (`RunNoDeepCapture`): a test for that leaves `DeepCapture` null. **ONE TRACE AT A TIME, replayed and
  drawn** (owner decision, 2026-12-02: "There should be no "Persistence" tracing - I do not want any overlay like that").
  **A REPLAY ZOOMS WHERE THE POINTER IS, AND IS SET ONLY TO WHAT CAN BE SET ON AN OSCILLOSCOPE** (owner requests, 2026-12-03: "it should
  only be possible to set it to something that can be set on scope"; 2026-12-04: "I actually want the zoom to follow the mouse pointer, and
  then it is okay to move the horizontal trigger outside of view" - about the trigger, always in the middle, from 2026-12-03 until then):
  the wheel turns a step of the model's own times per division a notch (`ScopeSteps`: the model's list, else 1-2-5), what is under the
  pointer staying under it - the screen's middle `ReplayView.TimeOffset` from the trigger (later is right of it), snapped to a tenth of a
  division and kept so that the screen shows as much of the recording as it can (`Kept`: all of it where it is narrower than the screen,
  else nothing past its ends). **The trigger off the screen is a marker at the edge it is past**, over the grid, pointing out to it
  (`VirtualScopeGeometry.TriggerMoment`; a recording's picture the same, `RecordingStill`); which way it triggers is drawn only while it is
  on the screen. The T/DIV control turns it about the middle, the offset kept; "As captured" puts it back as captured, and **a double-click
  puts the trigger in the middle, all else as it is** (owner request, 2026-12-04: "Doubleclicking in graph area should keep V/DIV as-is but it
  should center at the horizontal trigger level"; `ScopeReplayPlayer.CenterOnTrigger` - "As captured" until then). A view keeps its offset (`RecordingView`'s "offset", written only when not 0 - "Set view as baseline" with it); the times along the
  axis are the time at each line from the trigger (`ScopeAxes.Times(..., timeOffset)`). The trigger level no further than 5 divisions from
  the middle. **A DRAG MOVES THE TRACE, ITS TRIGGER AND ITS TIMES TOGETHER**, as a stopped oscilloscope's horizontal position (owner
  question, 2026-12-04: "shouldn't it then update the timing in the graph, as I am moving the entire graph? Likewise the horizontal trigger does
  not move?" - it went to the trigger nearest where it was let go of until then): `ReplayView.MovedTo`, snapped and kept as a zoom is, held while
  it lasts and played on from there. Live there is no offset: the wheel turns the oscilloscope's T/DIV.
  **THE SCREEN'S LOOK IS THE OWNER'S PICK OF SIX** (2026-12-03: "Bench + Soft lines + Glow"), the same live, replayed, in a recording's
  picture and in the replay on a collection's page: black, **the grid a dark SOLID LINE between every two divisions** (owner request,
  2026-12-04: "Can we try and have the grid as darker solid lines instead of the lighter dots?"; `VirtualScopeGeometry.GridLines`, one pixel,
  `ScopeScreenColors.Grid` #3e464d - 2 to 1 on the black, quieter than the frame and the axes, `ScopeScreenColorsTests`; dots from 2026-12-03
  until then) - a division up to 1.35 times as wide as high so that the graph has the width (`GridIn`), the trace a 2 px line over a soft halo. Every color is `ScopeScreenColors`, every pair of
  them held readable and the page's script held to them (`ScopeScreenColorsTests`). **The halo is worked out some three times coarser than
  the screen and drawn as ONE small picture** (`TraceGlow`, 5-9 ms a frame in software) - as wide, faint strokes under the trace it made a frame four
  times as slow (84 ms -> 320 ms at 20 us/div, measured) - and the page's script does the same with a small canvas. On the page a cell
  puts its name over its value by the window's width alone: wrapped by its words, a longer value moved the graph - below 1500 px, as
  between 1150 and 1500 a value on one line was cut ("0.75V" read "0"; 2026-12-04).
  **Pointed at, the replay is read** (owner request, 2026-12-02): a line at the pointer with the moment from the trigger and the volts as drawn
  (`ReplayCursor` - least to most where a column holds many points), a line ACROSS too, its volts on the axis, both one PIXEL
  (`VirtualScopeGeometry.OnPixel`), white in a dark casing, which is what is seen of it on the trace (owner request, 2026-12-03, of the
  magenta it was: "is this really the prettiest we can do this?"; `ScopeScreenColors.Cursor`). **Its box says Time, Vpp, Vmax, Vavg, Vmin**
  (owner request, the same day) - of the tenth of a division it stands on; **no Duty there** (owner request, 2026-12-04: "Isn't "Duty" more
  for the general picture, and not one-frame?" - in the box for a few hours that day). **The readings under the graph are Vpp, Vmax, Vavg,
  Vmin, Duty and Frequency, in that order** (owner requests, the same day: "add the "Duty" also to the bottom row", then of the frequency,
  first until then, "move this as the last in the row, after "Duty""). Duty is a replay's of the WHOLE RECORDING, as its frequency is (`DeepReplay.Duty`, `CycleDuty.Of`: the share of its
  whole cycles spent above the middle between its high and low levels - their 95th and 5th percentiles, a tenth of the swing either side of
  the middle to change state - "-" with fewer than two cycles; never "not 0 V", as a low at 0.3 V is still low), live the screen's
  (`TraceMeasurements`); the collection page's script works it out the same way (`duty`). Six readings since: the last, Frequency, is 1.75
  times as wide as the others on a narrow screen and a value too long for its cell is drawn smaller, to three quarters (`ScopePanelGeometry`,
  `VirtualScopeView.DrawNamed`) - the capture window's screen, some 400 wide, cut "1.28090 MHz" off. **Both SNAP, FINELY** - and a selection's
  ends (`ScopeSnap.Fine`: about a fiftieth of a division, the 1-2-5 step at or over it - 0.02 V at 1 V a division, 10µs at 500µs, a pixel or so;
  owner request, 2026-12-04: "a more loose movement when hovering, so it should probably not snap so much, as I sometimes want to be more
  precise"; a tenth of a volt and of a division from 2026-12-03 until then), a value said to the step's own digits; a view's place stays on a
  tenth of a division (`ScopeSnap.SecondsStep`), **and
  their box is as wide whatever it says** ("lock this entirely to always show the widest width") - of what it could say at the settings shown,
  which alone change it. **The axis with the marks is 0 V**, not the middle. **IT PLAYS ON UNDER THE MOUSE** (owner decision, 2026-12-02), a
  CLICK pausing it and playing it on - no drag is a click, **and a double-click (the trigger to the middle) is two of them**: a drag counts as
  no click, or a second drag begun at once where the last began put the trigger back in the middle (`thisLastWasClick`; the page's script the same, which
  a browser counts a drag as a click for). **SHIFT AND A DRAG SELECT A PART OF ITS TIME, live and replayed** (owner request, 2026-12-04:
  "When I hold down SHIFT, then I want to see a highlighted/selected area, and then the bottom row of data should show data for this
  selected area only. Also, I would like somehow to see the selected time span"; CRT.App's `ScopeSelection`, the player's `Selection` for
  every screen it plays on, the live one's too): its ends snapped as the crosshair is, in seconds from the trigger (the screen's middle,
  live), so it goes with the trace as it is moved and zoomed; under the trace a tint of `ScopeScreenColors.Selection`, over it the time
  OUTSIDE it darkened (`SelectionShadeShare` - the tint alone did not show under a thick trace), its ends in its color and its span at the
  foot of its band (at the top the crosshair's box stands); the readings' frames in its color, and the readings of it ALONE - its own
  frequency and duty cycle, not the recording's (`ScopeSelection.Measure`) - while the line beside the screen stays the pin's. A click with
  SHIFT lets go of it; it stays through another capture and another pin. The page's replay the same (`select`, `band`). Zoomed the trace is held only till the next frame
  (`thisReplayHeld`: the frames are others then). **Nothing under the screen may change its height
  as it is zoomed** - resized, the place pointed at moves: lines of a fixed height. **Neither zoom nor drag
  pauses it** (owner decision, 2026-12-02: "It should not pause when I zoom or move the image"), and "Set view as baseline" is of the
  trace the mouse zoomed or dragged it on (`thisReplayChosen`) - paused, of the one on the screen. **LIVE THE SAME** (owner request,
  2026-12-04: "When I am in "live view" ... I would like the same controls to work - e.g. zoom etc. and then it should reflect on scope. Also,
  I would like to see the same panel for the numbers"): the crosshair and its box read the live screen's own points, frame after frame
  (`DeepTrace.OfLive` - its middle, the time offset, at 0 s), and the wheel turns the OSCILLOSCOPE'S time per division; no drag, there is no
  time offset to move to.
  **ITS CONTROLS AND WHAT IT READS STAND IN THE SCREEN** (owner requests, 2026-12-03: "incorporate these controls into the "scope image, above
  the status numbers" - trigger level, T/DIV, V/DIV and 0 V position over Frequency, Vpp, Vmax, Vavg, Vmin; dials, and red LED displays in the run's
  window, until then): turned by their arrows, the wheel or a drag (`VirtualScopeView`), **IN THE ORDER T/DIV, V/DIV, Trigger level, Trigger type,
  0V position** (owner request, 2026-12-04; `VirtualScopeWording.ControlNames` - the collection page's script the same, `ScopeScreenColorsTests`),
  **the controls in a strip OVER the graph and the readings in one UNDER it** (`ScopePanelGeometry`, by the screen's size alone), live and replayed, a frequency said as "Frequency", never "Pulsing". **A captured clock's frequency is the WHOLE RECORDING's,
  the same on every trace of it** (`DeepReplay.Frequency`; owner report, 2026-12-03: 985.222 - 985.282 where the scope stood at 985.258)
  **- as the OSCILLOSCOPE'S OWN COUNTER says it where that agrees within 200 ppm** (owner report, the same day: 985.257 on the scope, 985.261 in
  CRT; `ScopeCounter` - its counter and its sampling clock run 4 ppm apart, and no working out of the points gets there); anything else's is the
  screen's, its edges placed BETWEEN the points (`TraceMeasurements`). **WHAT IS TRIGGERED ON IS THE FOURTH CONTROL, "Trigger type": a rising
  edge, a falling one, or a PULSE by its width** (owner requests, the same day: "A pulse-width trigger would be the most useful one to add for a
  replay. Remove the "Trigger on either edge""; 2026-12-04: "the 3 trigger types should be moved to there, and also be something that can be set
  by the scope" - buttons of their own under the screen, greyed out live, until then): a kind clicked or the wheel turned on it
  (`VirtualScopeView.TriggerTypePicked`), a pulse's way up and width under the screen (`PulsePicker`; CRT.Data's `PulseTrigger`: high or low,
  shorter or longer than a width, starting with one the recording - live, the screen - holds a few of). In a replay the replay's, kept with the
  thumbnail's view; **LIVE THE OSCILLOSCOPE'S** (`IBaselineScope.SetTrigger`, `VirtualScopeReader.SetTriggerAsync`), its level along, **BY THE
  MODEL'S OWN COMMANDS** (owner request, 2026-12-04: "please populate them in the "Edit my model", so everyone can find it for their scope. Plave
  it next after the "Set trigger level""; asked, "Commands CRT uses"; every rule `ScopeTriggerTypes`): twelve values of the model, each with "Try
  it", under "Trigger commands" in the editor's "Deep capture" part since 2026-12-05 (after "Set trigger level" until then) - "Read trigger edge", "Trigger on a rising edge" / "a falling edge", "Read pulse trigger", "Read pulse
  width (longer than)" / "(shorter than)", "Trigger on a high/low pulse longer/shorter than" (`{0}` the width), "Read pulse trigger level", "Set
  pulse trigger level" - **a trigger type is ONE value, every command it takes separated by ";"**, each sent on its own (`ScopeFormatting
  .SplitCommands`: split only at a ";" before ":" or "*"), **the channel no part of it**: the live screen sets channel 1 itself after the type, by
  the model's "Edge trigger on channel 1" / "Pulse trigger on channel 1". **Rigol's are written into the model as every command is** (the
  greyed placeholder and the fallback of 2026-12-04's morning went with "no built-in commands", above): `:TRIGger:MODE EDGE;:TRIGger:EDGe:SLOPe POSitive|NEGative`, or
  `:TRIGger:MODE PULSe;:TRIGger:PULSe:WHEN PGReater|PLESs|NGReater|NLESs;:TRIGger:PULSe:LWIDth|UWIDth {0}`, the pulse's own `:TRIGger:PULSe:LEVel`
  (stepped by the keys as the pulse's, `thisLiveLevelSent`) - read back by the readings, a pulse triggering at its END (a high pulse's slope is
  falling; `RigolPulseWhen` reads Rigol's answer words, the only ones CRT reads). **"Try it" and "Run full test suite" PUT THE TRIGGER BACK AS
  FOUND** (`ScopeCommandTrial.TryTriggerTypeAsync`, `TabOscilloscope.TriggerTypes.cs`): what it triggers on read first, a pulse sent at the width
  the scope has for its side, then the one found sent again - and NOTHING SENT where CRT could not set it again (another kind of trigger, either
  edge, a reading or the type found missing), the suite passing the six over and saying why; the suite reads every reading before it sets any
  type (its order, `ScopeCommandTests`). All twelve optional (`IsOptional`), a type or the pulse level passed over without the reading its value is
  taken from too; a model sent in carries them as any value (`OscilloscopeModelValues` by reflection - server 21.1.0). The edge commands were
  tried on the DS2202A for a day on 2026-12-03; **the pulse commands are the programming guide's, untried on it**. Another KIND of trigger reads
  "-": CRT replays none. A collection page's replay picks the same three in its strip (each kind a small canvas of its own - the script may hold no
  "http", so no SVG), a pulse's bar under its screen, as `PulsePicker`. **The kind picked is said in words in its cell too** (owner request,
  2026-12-04: "how can we also show the text for it, so it is clear? ... so it is always visible"): "Rising", "Falling", "Pulse"
  (`VirtualScopeWording.TriggerTypes`; the page's `KIND_WORDS`, held together by `ScopeScreenColorsTests`) beside the name and left of the
  kinds - over them where the names stand over their values - the cell wider than the others for it (`ScopePanelGeometry.WiderOnOneLine` 1.2,
  `WiderOnTwoLines` 1.5), name and word drawn smaller together to three quarters at most, the name cut short before the word (`TextsIn`). **A figure drawn as a button's content takes the color of the button's INSIDE** (`TextElement.Foreground`, inherited from the
  template's presenter), never the button's own `Foreground`: Fluent greys out only the presenter's, and the edges stayed black - "they still
  look enabled to me" (owner report, 2026-12-04).
  **A replay is ONE player, `ScopeReplayPlayer`**, with or without an oscilloscope - the capture window's, and `ScopeReplayPanel` for a place
  that has none (a collection's; the component info window's in phase 5).
  **"SET VIEW AS THUMBNAIL"** (owner request, 2026-12-02: "For the static image ... I want to select that view"): every picture drawn of
  the recording - thumbnails, the window's, the component info window's - is drawn by the view and the trace on the screen. **Kept on
  the baseline's ROW (`ThumbnailView`, CRT.Data's `RecordingView` as text; "" as captured), never in the recording**: a step of the
  draft, nothing uploaded again. It goes with its recording (captured again, none). **The row's T/DIV, V/DIV and trigger level become
  the view's** (owner decision, the same day: "should follow the image displayed initially, as it is what the user will see") - a step of the
  oscilloscope recorded with, so the sync on another takes the nearest (`ScopeValueMapper.TryMapTimeDiv` - for EVERY baseline since the
  code review of 2026-12-23, as Siglent's SDS1000CML+, CNL+ and DL+ step 1-2.5-5 and no baseline at 2, 20 or 200 was synchronized). As
  captured, the captured ones again. `RecordingPicture.Of`/`OfFile` ask for it so that no picture forgets it; server 21.1.0. **Its
  thumbnail - the line's and the pane's - changes AT ONCE** (owner request, 2026-12-04: "I want it to reflect instantly in the thumbnails"),
  drawn from the recording the replay holds (`ComponentPane.SetThumbnailView(..., trace)`) before the draft's copy is read again.
  **IN A ROUND GOING BY THE PROBE ALONE CRT PICKS THAT VIEW ITSELF** (owner request, 2026-12-08, a try-out: "let us try your suggestion for
  option 2"; CRT.App's `AutomaticView`, in `BaselineCaptureWindow.TakeDeepCaptureAsync`): ONE REPEAT OF THE SLOWEST PATTERN IN THE RECORDING
  A DIVISION - a clock's period, else what its edges repeat in (a video line), else the middle time between two rising edges; and a slower
  pattern of how much of the time the pin is high where that swings smoothly (AEC's bad lines - a data line's random bits swing too, but
  no two windows alike, and get the edges' view, never the whole recording's solid block) - the model's step nearest
  (`ScopeSteps.NearestTimeDiv`), between `ReplayView.LeastPointsAcross` and the whole recording. **AND THE V/DIV AND THE TRIGGER LEVEL: 1 V
  A DIVISION, 0 V THREE DIVISIONS BELOW THE MIDDLE, MORE VOLTS ONLY WHERE THE TRACE NEEDS THEM** (owner request, 2026-12-09, of U28's pin 2,
  a paddle line of 0 to 1.4 V shown at 200 mV a division: "default V/DIV must be 1V and the 0V position should be -3V, and then only in some
  cases where needed, this should be changed to 2V V/DIV - e.g. where it uses 12V or has some 9V power" - the fewest volts that filled the
  screen, 0 V where it stood, from 2026-12-08 - "leave the 0V position as-is" - until then; `AutomaticView.VoltsFor`, `TriggerLevelOf`):
  `DefaultVolts` with 0 V `ZeroDivisions` (3) down, then the model's next steps up while the trace's levels (its 5th and 95th percentiles)
  are not `EdgeRoom` inside the screen; 0 V stays three DIVISIONS down - -6 V at 2 V, so 12 V is on it - and goes to the middle only where
  that holds the trace at less than half the volts (a 9 V AC line, 12.7 V either way: 5 V a division there, 20 V three down); no finer
  than `MostVoltsZoom` (5) times the V/DIV it was captured at; the trigger in the middle of the swing, in its steps of 0.1 V (a pulse
  trigger's level as captured), never "-0". **A FEW SPIKES MAY GO OFF THE SCREEN** (owner request, 2026-12-08: "Your 2V V/DIV auto-adjustment seems to be used
  too much ... 1V would be sufficient ... a few spikes going below -1V ... is okay ... as long as the overal graph is within normal view"):
  at most `MostOffScreen` (0.1%) of the points - every point had to be on it until then, and an address line's ringing doubled the volts.
  **A STEADY PIN - "High" or "Low" - keeps its T/DIV, its V/DIV and 0 V as above, its trigger level where its noise crosses it most** (owner request, the same
  day: "ideally the trigger level is still set in a way so it will trigger something"; `AutomaticView.SteadyTriggerLevel` - the step it
  sits at and the steps either side, on the captured edge; a pulse trigger as captured). Measured both ways on the owner's C64: by the points alone a clock's ringing below 0 V doubled the volts, by the
  levels alone SYNC/LUM's brightest picture went off the top. Kept as "Set view as baseline" keeps a view, the row's settings that view's,
  the capture replayed from it; a steady pin, or too few edges, as captured. With "ENTER to start each capture" checked what was set is
  kept. Measured on the owner's ten DS2202A captures of a C64: the clocks at 1 us/div, AEC at 500 us/div, SYNC/LUM a raster line (50 us/div),
  10-80 ms a recording off the UI thread. **A PATTERN LONGER THAN THE CAPTURE IS CAPTURED AGAIN, LONGER, ON THE SAME PIN** (owner request,
  the same day: "Also do point 2, and then I probably need to get another distinct sound for that, so I know I need to repeat the same
  pin"; `AutomaticCapture.CaptureAgainAt`, `BaselineCaptureWindow.CaptureAgainLonger`): where the slowest pattern is not seen `RepeatsLeast`
  (3) times in the recording, nothing of it goes into the draft, the oscilloscope's T/DIV is set to `LongerBy` (10) times the one
  captured at - the model's step, never past `LongestTimeDiv` (20 ms, Rigol's slow sweep beyond it) - `CaptureBeep.Again` sounds, the words
  say to touch the same pin again at that T/DIV, and the probe is felt on it anew, back on it already or not, once the oscilloscope is set
  and read again. **AND WHERE FEWER RISING EDGES THAN THE SCREEN HAS DIVISIONS CANNOT SHOW ONE REPEAT A DIVISION** (owner request, 2026-12-08:
  the 250425's U28 pin 2, a paddle line - the SID's RC ramp every 512 us - captured at 10 us/div into 0.7 ms with one edge, "it should much
  better use 500uS to capture many more of those spikes and then it should have its trigger level adjusted so it is within range of the
  measurement"; `AutomaticView.FewEdgesPattern`, `AgainAt`): at the model's step nearest the longest stretch without an edge, once it is
  past the recording's own division by more than `HoldsAlready` - so captured at the T/DIV it is shown by. **WITH TOO FEW EDGES TO TELL THE
  PATTERN BY - under `LeastEdges` (3) - AS LONG AS CAN BE, THE VIEW ZOOMING IN** (owner request, 2026-12-09, of U28's pin 6: "this should
  have been done in 5mS T/DIV (or even one higher) ... I would rather start out in a higher T/DIV and then have less details in the lower
  T/DIVs but then being capable of viewing the overal trend"): the longest step, at most 20 ms, at which the narrowest run seen is still
  `LeastPointsPerRun` (5) points (`NarrowestRun`, `LongestShowing` - the PLA's 0.3 us /I/O dips allow 5 ms of 1.4M points) - the paddle
  lines at 10 us/div go to 20 ms and are shown at 500 us/div. **A PIN GOING AWAY FROM WHERE IT SITS NOW AND THEN IS NO STEADY PIN, HOWEVER
  LITTLE IT GOES** (`AutomaticView.ExcursionsOf`; the same day: U28's pin 6, a CIA line high and pulled low for 39 us at every 60 Hz keyboard
  scan - one dip in 7 ms at 500 us/div, under the 5th percentile, kept as a steady 5 V and never captured again; then its pin 1, humps to
  0.6 V of 130 to 275 us with the same scan, steady at 5 ms/div: "How to detect spikes/dips better, and then make sure we have "enough" of
  them shown?"): gone `ExcursionVolts` (0.5 V) from where it sits for `ExcursionLeast` (50 ns) and two points, each going lasting until it is
  back half that far and taking in what follows it sooner than either lasted (`Joined` - a hump's ringing, some 400 us of 2 to 13 us
  goings), it is measured from the edge of its noise on that side to where it goes - so triggered again halfway between, clear of its noise
  (pin 4's, -0.08 to 0.4 V, put it at 0 V measured from the far edge) - and its goings are its edges. Measured on the owner's 64 captures:
  noise at most 0.48 V from where a steady pin sat for two points or more, or 0.72 V for 8 ns; the lines that go, 0.6 V (U28's pin 1) to
  5.4 V (its pins 6 and 12). **Never on a busy line's own guessed patterns**: measured on the owner's 64 deep captures, the PLA's address and
  select lines "found" ones scaling with the recording (132 us in 0.7 ms, 505 us in 2.8 ms) and would have been captured again and again;
  on those 64 only U28's paddle, control and switch lines, the PLA's BA, /ROML and /I/O are captured again - the switch lines 1 and 4 at
  5 ms/div to 20 ms, a keyboard scan a division. **Captured again, the trigger level is the middle of the swing** (`TriggerAgainAt`; the paddle lines' 0 to 1.4 V had been captured
  under 2.1 V), a pulse trigger left as it is. At most `MostLongerCaptures` (2) times a pin, the next capture going in as it is. The T/DIV and
  trigger level the round went by are put back once that pin is captured, another pin shown or the round over (`PutRoundSettingsBack`).
  **A ROUND BY THE PROBE ALONE STARTS AT THE DETAIL T/DIV, AND A STEADY PIN IS LOOKED AT LONGER** (owner report, 2026-12-10, of U18 on the
  250425: every pin at 10 ms/div - the round never set the T/DIV shorter, and the oscilloscope stood at 10 ms - "When this is either HIGH or
  LOW, then it should use the higest possible T/DIV that can capture all details at lowest T/DIV", pin 8's spikes now and then "the trend";
  asked, "Detail, then a long look"; then "why not use 50 us instead of 20 us as standard?"): as the round starts, and as "ENTER to start each
  capture" is unchecked, the oscilloscope is set to `AutomaticView.DetailTimeDiv` - the model's longest step at which the deepest memory
  (`DeepMemoryProfile.PinDepth`) still holds the fastest sampling over the screen's divisions - 50 us on the DS2202A (measured: 10, 20 and
  50 us/div give 1.4M points at 2 GSa/s, 0.7 ms; 100 us halves the rate); a pin with no trigger is never kept as its 1,400-point screen there
  (`DeepCaptureInRun.KeepsSteadyScreen` false). A pin reading steady at it is captured again at the model's longest, at most 20 ms
  (`IsSteady`, `CaptureLonger.Steady`, `VirtualScopeWording.RunSteadyLonger`, the falling tones): steady there too, the detailed capture is
  kept (`thisRunSteady`); going away from where it sits now and then, the long one.
  **THE LIVE SCREENS OF THE TOUCH DECIDE THE T/DIV OF THE CAPTURE: `LiveScout`** (owner request, 2026-12-11, after a round of the 250425's U28
  with 12 of its 14 pins captured twice, "a little nightmare", and three more of mixed results: "re-investigate if you can come with a solid
  method for me holding down the probe on a pin, and then you evaluate via the incoming live-data what is the best T/DIV to capture this deep
  capture in. The idea is to get the most details in the lowest possible T/DIV (50 us) - but if there are sporadic dips/spikes then a higher
  T/DIV is needed to capture that it will have these sporadic dips/spikes, and not only show as either High or Low"; `CaptureOrLookFirstAsync`,
  `ScoutThenCaptureAsync`, `CaptureLongAtOnceAsync`). It replaced two rules of the same day, never released - `FirstCapture`, the felt screen
  judged as its capture would be, and `QuietLook`, a look that could only prove a pin quiet. **A live screen is 700 COLUMNS, each its least and
  most** - it keeps every dip and spike, however narrow (measured: a SHALLOW memory read, 140k and 14k points, found NONE of U18 pin 8's
  sub-200 ns spikes, the screen every one), and says nothing of how narrow. Two scales: the DETAIL screens of the touch, free (`thisRunHeld` -
  from the one after the probe is felt, which may be it settling, to the one it is held on, a screen sent again counted once), and a LOOK at
  the longest, 20 ms, a second or so on the same touch (`LiveScout.SettleScreens` screens' time let go of, `LookScreens` taken - by TIME, never
  by counting new screens: a clipped 12 V pin sends the same bytes for ever). **(1) BUSY** - every screen of the touch a logic swing
  (`BusyVolts` 1.5 V between its 5th and 95th percentile) with `BusyEdges` rising edges, counted past a quarter of the swing: captured at the
  detail AT ONCE, no look, AND THAT CAPTURE KEPT, never taken again, longer (a clock, R/W, the bus lines - `thisRunScouted`, as a looked-at
  pin's; owner report, 2026-12-11, of U18's pin 11, an address line taken again at 500 us for a pattern `AutomaticView` guessed in its
  capture: "it looks all yellow ... I would have liked that it actually did the capture also in 50 us" - at 50 us it still reads as heavily
  pulsing, and zooms in to all its detail; so AEC's bad lines stay at the detail too). The SWING tells it from noise, which crosses its own middle hundreds of times a screen (measured: /RES
  and /CS 1.0-1.1 V of it, the bus lines 4.9-6.4 V). **(2) ELSE THE SLOWEST THING THE SCREENS SHOW THE PIN DO**: a screen's BULK is its middle
  column (a column there is, never the mean of two); a column is AWAY, down or up, further from it than 0.3 V, 0.3 division or HALF THE BULK'S
  OWN HEIGHT, whichever is most (a fixed 0.3 V read an address line's ringing, wandering 0.4-0.8 V on a 6 V band, as "something every few
  ms" and captured the bus at 1-10 ms), until back within half of that (a ramp's noise would flicker at the band's edge); FLAT is fewer than
  3 columns away and none three times that far. The columns are RUNS of home, down and up; the state of the longest run is read, and where
  its runs are of two kinds - lengths jumping 3 times with half of them under the jump - ONLY THE LONG ONES (BA's bad lines fall on 4 columns
  of 5 through the picture, a pattern of their own every 2 ms; the vertical blank's 18 columns are the frame); **the time between the starts
  of two such runs, the MEDIAN over the scale's screens** (one spike missed does not double it - half the longest gap did), a screen's own
  length with no two on any. The look first, where it is not flat and its runs start 3 columns or more apart; closer, a detail screen's
  length; flat, the touch's screens - only what TWO of them show; flat at both, steady. **(3) CAPTURED ONCE AT THE MODEL'S STEP NEAREST A
  THIRD OF THAT TIME** - four or five repeats across the screen, as the owner's hand-set baselines show them - never under the detail nor over
  the look's, triggered halfway to where the pin goes (an edge trigger's level; `LiveScout.TriggerOf`), the round's settings put back after it.
  **That capture is KEPT WHATEVER IT READS** (`thisRunScouted`): no "Redo", no falling tones - U28 pin 1's dips, 0.45-0.55 V at the capture's
  own 0.5 V, had read steady one long capture in three. Only what ONE screen of the look showed and the others did not - a single dip, or the
  probe moving - is not SURE: captured at the longest and, reading steady after all, again at the detail (`thisRunLongAtOnce`,
  `CaptureLonger.Shorter`, `RunSteadyShorter`). Where no look can be made - the oscilloscope not saying it is at the detail or never at the
  longest, a model with no longer step, "ENTER to start each capture" - the pin is captured and judged as on 2026-12-10, above. **HELD TO THE
  T/DIVs THE OWNER SET BY HAND in the published baselines of the 250425** (`board.json`'s `scopeBaselines`, PAL), on real screens of all 28
  pins of U18 and of U28's (`LiveScoutTests`, the screens in `LiveScoutScreens`): steady pins, PHI2, R/W and the 13 bus lines at the detail
  (by hand 1-50 us), /CS 5 ms (5 ms), the paddle lines 200 us (200 and 500 us), U28's switch and control lines 5 ms (5 and 10 ms); BA, a burst
  of chip selects and a 50 Hz line only on made-up screens. **A screen is read at the T/DIV the oscilloscope SAID, never the scale that came
  with its points** (`ScoutScreen.Of(channel, secondsPerDivision, divisions)`): set from 20 ms back to 50 us, the DS2202A answers 50 us at
  once and, one time in two, the 20 ms screen's time step in its preamble for some 0.1 s more (`VirtualScopeReader.ReadScaleAsync` asks again
  until it follows - U28's pin 3, touched right after pin 2's 20 ms capture, was judged as a screen 280 ms long). **The screen read right
  after a `:SINGle` lags** (it showed the acquisition before): the look reads the LIVE screen, running. A test's screens say 1 us/div, so no
  pin is looked at but where a test asks (`FakeBaselineScope.NowAt`, by the T/DIV set last); one that changes what the look sees holds it
  open (`LookHeldForTests`, `LookScreensTakenForTests`) - never a pause.
  **A PIN WHOSE SCREEN IS CUT OFF HAS THE OSCILLOSCOPE'S VOLTS RAISED FOR IT FIRST: `ScreenClipping`** (owner report, 2026-12-11, of U18's
  pin 28, the 12 V supply, captured in a round by the probe alone at 1 V a division with 0 V three divisions down: "it shows as a pure flat
  line, and that seems not right - surely there must be some noise there?"; `WidenThenCaptureAsync`, `SetRunVolts`, `PutRoundVoltsBack`). A
  point is a byte: 255 is everything at or over what the converter measures - on the DS2202A some 1.1 divisions past the screen, 8.12 V
  there - and 0 everything at or under it; all 1.4 million points were 255, and no view shows what was never measured. So the screen the
  touch is felt on is read for it: a hundredth of its points at an end (`Share`), and it is cut off there. **At its top alone: the model's
  next V/DIV, 0 V staying where it stands in DIVISIONS** (three down at 2 V is -6 V, 12 V on it); **at its foot alone with 0 V under the
  middle: the same volts, 0 V in the middle; at both, or its foot with 0 V in the middle: the next V/DIV, 0 V in the middle**
  (`ScreenClipping.Wider`). Set by the model's own commands - `IBaselineScope.ApplyAsync` of a row with its V/DIV alone, THEN `SetZero`, as
  0 V is set in volts - and read back `SettingsAgainAfterMilliseconds` later; the screens from then on (the first few, or what came in
  0.4 s: a pin still cut off sends the very same bytes for ever) widened again while cut off, `MostSteps` (4) times; then the pin is
  captured as any other, those screens its touch (`ScoutOrCaptureAsync`). Once a pin (`thisRunVoltsTarget`), and the volts and 0 V the round
  went by are put back once it is done with - captured, another pin shown, the round over. Only a deep round by the probe alone: with "ENTER
  to start each capture" the oscilloscope is set by hand. A test's oscilloscope says what it reads by the T/DIV and V/DIV set last
  (`FakeBaselineScope.NowBy`).
  **WITH "Deep capture" THE OSCILLOSCOPE IS LEFT AS IT IS SET**, whatever pin is shown (owner decision, 2026-12-02: "leave it as I set it, as
  the new capturing will have it differently" - each pin set it as its old baseline was measured until then, as a screen's capture
  still does; `SetScopeFor`). **THE VALUE OF EVERY DIVISION STANDS ALONG THE AXES** (owner request, the same day; `ScopeAxes`), on
  the screen and on a recording's large pictures (500 px and wider), as many as there is room for: the times from the MIDDLE of the
  screen - a replay's trigger - as the crosshair's is, and the trigger's level beside its marker.
  **THE 0V POSITION** (owner request, 2026-12-02; written "0V position" since 2026-12-04, as the screen writes a volt) is a fourth control, and
  the 0 V marker dragged - the replay's (`ReplayView.ZeroDivisions`,
  in divisions from where it was captured) or, live, the oscilloscope's own channel offset (`IBaselineScope.StepZero`,
  `VirtualScopeReader.MoveZeroAsync` - nothing sent for a scale of 0) - **by 0.5 V, or a division where that is less** (owner requests,
  the same day: "should actually step 1V at a time", and 2026-12-04: "I would like to control this in intervals of 0.5V instead of 1V";
  `ZeroPosition`, the one rule - the collection page's replay by the same numbers, `ZERO_STEP`, held by `ScopeScreenColorsTests`), said in
  volts. **THE 0 V MARKER IS A FLAG SAYING "0V", AS LARGE AS THE VOLT LABELS** (owner requests, 2026-12-09: the channel's "1" marker "as
  the 0V", then "the "0V" font should have same size as the other volts ... Should be same for web replay and everywhere else this is used";
  `VirtualScopeGeometry.ZeroFlag`/`ZeroFlagLabel`, every size a multiple of the labels' text, `VirtualScopeWording.ZeroFlag`): its point on
  the grid's edge at 0 V, the volt label it would cover left out (`ZeroFlagClear`), and while 0 V is off the screen (it may be 16 divisions
  away) it stands at the edge with an arrow up or down in its point (`OffScreen`) - never claiming the edge is 0 V. The live screen, a
  recording's large pictures (`RecordingStill`, 500 px and wider, which write the volts) and the collection page's replay (`zeroFlag`, its
  numbers held to CRT's by `ScopeScreenColorsTests`) alike; a thumbnail, with no volts written, keeps the small arrow. **AN AUTOMATIC RUN SETS IT AS IT STARTS**
  (owner request, 2026-12-04: "I do not understand why ... "defaults" to 0V position is -3.5V? I think the 0V position should default to
  whatever the previous measurement was, and if no number for that, then it should be -3V as default" - the -3.5V was the oscilloscope's own,
  never CRT's): where the previous baseline of the pin it starts on puts 0 V, a recording on this computer (`ZeroPosition.OfRecording`, its
  thumbnail's view counted), else `ZeroPosition.RunDefaultVolts` - `IBaselineScope.SetZero`, steps asked before it dropped, those after it
  from there; once going the scope is left as it is set. **THE TRIGGER LEVEL IS MOVED ON THE GRAPH** (owner
  request, the same day): its marker, and live anywhere along its line, dragged or by the wheel, 0.1 V a step (owner request, 2026-12-08:
  "adjustable to 0.1V... so, 0.1V, 0.2V, 0.3V etc." - a quarter of a volt until then; `ScopeFormatting.TriggerLevelStepVolts`, every
  step written by `ScopeFormatting.TriggerSteps`, never 0.30000000000000004; the collection page's replay the same, `LEVEL_STEP`) - drawn where it is moved to
  until the oscilloscope says so (`DraggedMarker`). **Its line is a DISCREET DASHED LINE UNDER THE TRACE, always** (owner request, 2026-12-04:
  "a discrete dashed line for the trigger level (same color as the marker and text for trigger level)"; drawn only while pointed at until
  then): half the trigger's color (`ScopeScreenColors.LevelLineShare`, `LevelLineDash`), all of it while pointed at or dragged - on the screen,
  a recording's pictures and the page's replay alike. A marker off the screen stands at its edge. **And the trigger's MOMENT is the same
  dashed line DOWN the graph**, while it is on the screen (owner request, 2026-12-04: "Like there is the dashed line for the vertical trigger
  level, then have the same for the horizontal trigger"; `VirtualScopeView.DrawMomentLine`, `RecordingStill`'s `DashedDown`, the page's script).
  **Which way it triggers is drawn beside its moment, never at its level** (owner requests, the same day; `VirtualScopeGeometry.TriggerSlope` -
  the large pictures of recordings too). **BESIDE THE SCREEN ONE PICTURE, "Current and active baseline": the pin's baseline as the draft has it
  NOW** (owner request, 2026-12-04: "I always only want to see ONE previous baseline, and if I click the "Set view as baseline" then it should
  that. Probably rename the "Previous baseline" to "Current and active baseline"?" - "Previous baseline", the old one kept beside a capture,
  until then; the screen-capture comparison keeps it) - the old one while a capture waits, the capture once accepted, drawn anew by "Set view as
  baseline"; the run's window shows the same one. **POINTED AT, its recording replays IN it; CLICKED, ON THE SCREEN** (owner request, the same
  day: "when I hover it, it can do the replay, but clicking that thumbnail will then go into this same "virtual oscilloscope" window, where I can
  control this replay"; `RecordingHoverReplay` - a screen laid over the picture in the picture's own shape (`RecordingStill.HeightOfWidth`),
  taking no pointer, its player `ScreenOnly` (no controls, no readings: squeezed into a picture's size they covered the trace) - and
  `BaselineCaptureWindow.ReplayBaselineOnScreenAsync`, its screen `CaptureScreen.Baseline`): turned there as a capture is, "Set view as
  baseline" setting ITS row's view, "Show live" (or "Show capture") going back; until another pin, a capture, or another way of capturing chosen. **In
  an automatic run too, the run WAITING while it is on the screen** (owner report, 2026-12-04: "clicking the "Current and active baseline"
  thumbnail only opens it in a new static window - not in the "virtual scope" window?"; `VirtualScopeWording.RunHeldForBaseline`) - as for
  "Show capture": "Show live", Right or Enter go on. Only one whose recording is not on this computer is seen large. Its recording is read off the
  UI thread, the last three kept (`ReadBaselineTraceAsync`).
  **Over the tab's ONE session, in turn with all else** (`TabOscilloscope.DeepBaselines.cs`) - a second connection knocked a DS2202A off the
  network. **40 ms between two live readings**: flat out it hardly takes new traces. **A deep capture is called off only BETWEEN two
  exchanges** (`DeepMemoryReader`): a read given up halfway leaves its answer on the connection for the next question. It is put back as found,
  step by step (`ScopePutBack`). A capture has its own notice and "Cancel capture", never "please wait": it waits for the probe. **Its read is
  counted down, "Oscilloscope memory being fetched: Reading 1.3 MB; about 4.4 secs left"**, ten times a second, to a tenth of a
  second (owner requests, 2026-12-04 - how much was read already said too, "Reading 123 KB of 1.3 MB - ...", for some hours; `DeepReadCountdown`,
  `DeepReadTicker`): the memory comes in a few large reads, so the moments between are
  worked out from the read speed - measured once a quarter of a second of reads is in, the model's until then - and what it says never goes back.
  **A RUN IS SHOWN IN THE VIRTUAL OSCILLOSCOPE** (owner request, 2026-12-02: "popout to its own window ... The live view should be
  largest"; `BaselineRunWindow` - a run's own window until 2026-12-05, every capture's since): opened as a run begins; its place kept
  (`UserSettings.BaselineRunWindowPlace`). **It STAYS as the run ends** (owner request, the same day: "Do not auto-close the window, as I
  cannot finish processing the image before it closes ... select the thumbnail image in here"): the capture replayed, "Set view as
  baseline", pin by pin - until closed by hand, which ends a run too and leaves nothing live, or the page closes. Another way of
  capturing chosen on the page stops a run and leaves the window. **"Image capture" runs too** - the probe felt on the live screen as
  ever, each pin's SCREEN captured into the draft, the oscilloscope set for the next pin. **"Set view as baseline"** ("Set view as thumbnail" until 2026-12-04 - owner request: "as this is
  then the new baseline"; the collection window's keeps its name, a collection's capture being no baseline) **shows in the run window's ONE
  picture, "Current and active baseline"**, changed as the button is pressed (it follows the capture window's - `BaselineFrame` - which a "New
  baseline" frame over "Previous baseline" did on 2026-12-04 until the owner's "I always only want to see ONE"). **"Show capture" in a run holds it** (`thisShowCapture`): nothing is read or felt until "Show live" or
  another pin. **It says what the page's hidden controls say** (`ScreenModels` - `Follow`, bindings) and knows nothing of pins or the
  oscilloscope - so a sentence shown there goes into its block by `BoldRuns.SetMarkedText`, never `ShowMarked`, which nothing follows;
  its buttons' clicks are the page's handlers, wired as it opens. **The readings are said at once as its first screen comes**
  (`ShowLiveFrame`: no screen yet stamps no time - opened before any reading, a steady screen's readings were never said). The
  screen's markings grow with it (`MarkingsUnit`).
  **"CAPTURE BASELINE FOR 12 PINS" GOES ROUND THE CHECKED PINS WITH THE PROBE ALONE** ("Start automatic run" until 2026-12-06; phase 4,
  owner decisions of 2026-12-01 and, after the first try-out, requests of 2026-12-02; `BaselineCaptureWindow.AutomaticRun.cs`, what the
  probe does `ProbeWatch`): held for 0.25 s a pin is captured, into the draft AS SOON AS IT IS READ - a step each - and the next shown. **The probe is seen in the air before every
  pin**, so none is captured as the next one. **FOUR SOUNDS, no more** (owner request, 2026-12-02: "simplify the tones/beeps ... That's it" -
  three; the fourth 2026-12-08, owner request: "another distinct sound for that, so I know I need to repeat the same pin"): one short beep
  felt, two higher captured - lift, one long ready for the next, and three FALLING the same pin again, captured longer (`CaptureBeep.Again`,
  above); their Hz are constants at the top of `CaptureBeeps` for the owner to tweak, and the window sounds them, never the tab.
  **"SAY THE PINS OUT LOUD" - THE LONG BEEP'S PLACE TAKEN BY THE PIN SAID** (owner requests, 2026-12-08: "I am 100% focussed on the probe
  and the IC ... can we then somehow use a speech engine to say the number I need to probe next?", "have a good quality and clear voice",
  "do keep those tones still, as I may want a switch between the two options"; `CaptureVoice`, a checkbox beside "ENTER to start each
  capture", `UserSettings.CaptureSaysPins`, checked by default, handed in as `ComponentPane.SaysPinsSetting`/`RememberSaysPins` - a test's
  pane unchecked): "Pin 14" for the pin to probe - once while it is the one, the first too, and in a round waiting for Enter as each pin is
  shown - "Redo pin 14" for the same pin again (a slip, silent in beeps; a pattern longer, after its falling tones), "Done" at the end and
  after a capture of its own. Felt, Lift and Again stay. **The clips are RECORDED, never synthesized in CRT**: Kokoro-82M's "af_heart"
  voice spoke them once (`Assets/Voice/make-capture-voice.py`, its header saying how to make them again), "Pin 1" to "Pin 208" (QFP-208,
  the largest case `ComponentVocabulary` names - `CaptureVoiceTests` fails on a larger one), "Redo" and "Done", 16-bit mono PCM WAV at
  24 kHz in ONE zip (`Assets/Voice/Capture voice.zip`, 10.5 MB, an `EmbeddedResource`) - a pin past it or named has no clip, and beeps.
  Played by winmm's `PlaySound` from memory on Windows alone, as the beeps are, **every sound in ONE queue, oldest first**
  (`CaptureBeeps.InTurn` - two `Task.Run`s under a lock could swap the Again tones and "Redo pin 14"); a saying a newer one was asked
  after before it began is left unsaid. **A ROUND GOES ROUND EVERY PIN IT NAMES, CAPTURED BEFORE OR NOT** (owner
  report, 2026-12-04: "I actually want to do the same again, then I click again the "Start automatic run", but it does not do anything"):
  from the pin shown when it is one of them, else the first, each capture over the one before; with nothing checked or selected it says
  so (`ComponentPaneWording.RunNothingPicked`). **The screen is LIVE all through a run**, a pin captured before too: in a
  replay the keys turn the replay. **A slip is told before the capture by the live readings, and by the
  capture itself** (`ProbeSlip`: half of it the air's where the live screen's was not - the 50,000 points round the trigger are
  read and asked first; twice in a row at most). **A ground pin IS felt** - the board's noise, measured 0.28-0.36 V peak to peak against the
  air's 0.12-0.16 - and captured by itself after 6 s (`PinReadingWords.ReadsAsTheAir`, by the pinout). **A pin is captured with 1.4M points**
  (owner decision, 2026-12-01, kept 2026-12-02 - 8.4 s a pin where 140k is 2 s; `DeepMemoryProfile.PinReadSeconds`, whose limit of 7.5 s
  had a read speed of 182 KB/s take 140k unsaid): the same rate at 1 us/div, ten times it from 200 us/div - at 10 ms/div 140k is one point
  a microsecond, and a 1 MHz signal's pulses are missing. **Nothing beside the read itself is waited for** (Lift to the next tick 1.2-1.5 s
  more than the rest of the memory takes to read): the scope is put back as found once, AS THE RUN ENDS (`EndDeepRunAsync`,
  `DeepMemoryRun`) - in between only its live screen - while the capture is accepted. It tells nothing of the probe while its settings are not known
  (`thisKnownSettings`). It stops - why said - at what it cannot do, at Escape and "Stop capturing", and as the window closes. **The oscilloscope
  gone, it WAITS and goes on once it is back** (owner report, 2026-12-02: it ended at every drop, "not connected" left standing),
  what it found at first kept for the new session (`DeepMemoryRun.IsOnNewSession`).
  **"ENTER to start each capture"** ("ENTER to start capture" until 2026-12-06; owner request, 2026-12-02: "tweak my measurement before each
  measurement"): the touch is felt, not heard -
  "only when I am doing the actual measurement", so the short beep is the capture's own trigger's - and
  captured on Enter alone - no ground pin by itself - its settings read anew, as they may just have been set. **No long beep before the
  first capture** (owner request, 2026-12-04: "it should only beep when I have pressed ENTER _and_ it detects a trigger point"; the run's
  start, a pin picked and a slip were heard until then): the long beep is the one after a capture, ready for the next pin
  (`CaptureBeeps.IsReadyHeard`). **Enter on the page is the capture button**; in the virtual oscilloscope it captures the pin shown. **A key's step reaches the scope a moment later** (the "Oscilloscope" tab's queue), so the settings are read
  once more 0.6 s after it, and not known until then.
  **A capture's 0 s is its trigger, which the memory's own is not** (`DeepTrigger`; a DS2202A keeps it some 130 points late at 140k, 1,030 at
  1.4M - half a division at 1 us/div). **No "STOP" is a capture's end before its memory can have filled** (`DeepMemoryReader`: at 10 ms/div one
  came at once, the memory empty).
  **A STEADY pin that never triggers keeps its SCREEN, not its memory** (`NeverTriggersAsync`: "AUTO" for a second, and a screen swinging
  less than 0.5 V - seven seconds of memory hold no more; a 1 MHz signal below the trigger level was 1,400 points at 10 MSa/s before its
  swing was asked). **"TD" is not always a trigger**: a DS2202A says it for some 0.3 s after ":SINGle" with nothing to trigger on, then
  "WAIT" - taken as one, the force was never sent and the capture waited for ever (`DeepMemoryReader`). **A deep capture fills in an EMPTY expected reading
  (`PinReadingWords`, the published words), and a regular clock's FREQUENCY, in six digits, replaces what stands there** (owner request,
  2026-12-03: "show the frequency in the "Expected reading"") - a typed word stays for anything that is no clock.
- **A SETTING IS SHOWN WITH THE REAL MICRO SIGN, STORED WITH "u"** (owner request, 2026-12-03: "everywhere shown"; CRT.Data's `MicroSign.Shown`):
  "50us" in the data, the models and what CRT 4.0 reads, "50µs" where somebody reads it - the component info window, the pane's facts, the screen,
  a worklog, a collection's window and page. A box that is typed in shows what it stores.
- **THE CONVERSION MAKES EVERY BOARD'S PINOUTS** (owner decisions, 2026-11-06: "populate all boards having KiCad data
  with its pinouts", every board's scope baselines too, and "Conversion adds them"; CRT.Data's `ConversionPinouts`, run by
  `DataTreeConversion.WithPinouts`): the pins a board's scope baselines and its KiCad data say, and the package its footprint or
  baselines make certain, only where the board has none - so release day's conversion makes them again. It was a temporary tool on the
  "Pinout" page until that day ("Create pinout from oscilloscope baselines", "Create pinouts for the whole board",
  `BaselinePinMigration`) - gone with its release guard. **CRT's KiCad reader is CRT.Data's for it** (`KiCadProjectLoader`,
  `KiCadRawProjectLoader`, `KiCadProjectData`, `KiCadComponentTable`, `KiCadPinTable`, `KiCadSheetNetAliases`, `KiCadSymbolPlacement`,
  `StampedLruCache`; their tests stay in CRT.App.Tests) - how many components a VIEW shows needs the app's marking geometry, so that is
  `BoardKiCadFacts.CountsByView`. **The proof allows only that addition** (`DataTreeConversionShippedDataTests`: a package filled where it
  was empty, every pin the workbook had kept). **A PIN'S DIRECTION: WHAT A CONTRIBUTOR TYPED, THEN THE DATASHEET, THEN KiCad, THEN
  "Unknown"** (owner request, 2026-11-17: "convert the data, so it also will show correctly in the text part of it ... make sure it also
  gets done when we go-live"; and, the same day, "OK to what you suggest for 1-4" - CRT.Data's `DatasheetPins`, the ONE order, which the
  conversion, "Fill pins from KiCad" and the KiCad import all go by; server 11.1.0): **a direction is the CHIP's, and KiCad's pin type is no
  measurement of the board** - it is typed by whoever drew the symbol, for KiCad's wiring check, and the boards' projects type the same chips
  three ways (the 250407's 6510 and ROMs all "input", the Open128's 6526 exactly its datasheet, the 250469's every chip "input"). So a chip
  CRT holds the datasheet of - a logic chip (`LogicChips`) or another IC (`IcPinouts`: the CPUs, CIAs and VIAs, video and sound chips, ROMs,
  RAMs and PLAs of the published boards, directions only, checked against the pin names the boards give them) - takes the datasheet's
  direction for every pin, keeping only a "Not connected" the board says (an unused output) and what it says of a pin the datasheet leaves
  unconnected or unsettled ("?" in `IcPinouts`). **A KiCad symbol typing every signal pin "input" gives no direction at all**
  (`KiCadComponentPins.WithoutUntypedSignals` - no chip has no outputs). Typed directions are never changed: every writer fills only an
  empty one, the conversion its own "Unknown" too. For one afternoon KiCad came first (the owner's earlier decision, reversed once shown
  that table). **AND THE EXPECTED READINGS IN PLAIN WORDS** (owner request, 2026-11-17: "I would actually like to convert this in to
  normal words like "Low" and "High" ... make sure it is also done on go-live day"; asked, "FLOAT" and "VIDEO" too; CRT.Data's
  `ReadingWords`): a scope baseline's "HIGH" is "High", "LOW" "Low", "FLOAT" "Floating" and "VIDEO" "Video", each wherever it stands
  as a word ("LOW (or floating?)", "LOW/FLOAT" - FLOAT and VIDEO only as the whole reading until the owner's "yes, reword those also"
  the same day) - 2,830 of 13,862 readings; the shipped-data proof allows exactly that, and a 3.x draft converted gets it
  in the draft and its base. A reading typed in CRT stays as typed. All four 4.0 trees were converted again that day over Z: (the test
  trees' 250407 lost the test publishes of 2026-11-14 - the owner's choice). **AND SUCH A CHIP GETS EVERY PIN AND ITS CASE**
(owner request, 2026-11-17: "Can you now draw also this IC? (and add its pins in data migration) (when go-live)", then of every chip not
drawn; `ConversionPinouts.WithDatasheetPins`, server 12.0.0): the pins it lacks with the datasheet's names and directions, a name where
a pin has none, the datasheet's case where the row names none (`IcPinout.Package` - a DIP of its pins, the CX20185's QFP-44) - the C128 250477 and the
CPC 664, with no baselines and no KiCad data, had no pins or case on any chip, so CRT drew none. **The 64H156 (251828) is matched by
its PART NUMBER alone** (`=251828-01`/`-03`, `=64H156-01`/`-03`): its -01/-03 have 40 pins, its -02 42, so "64H156" alone says neither
and gets nothing; the 250477's is a -01 of 40 pins (owner, 2026-11-18: "I just counted them") though its schematic numbers the 42-pin
one. **THE AMIGA 500's AND 1000's CHIPS ARE THERE BEFORE ANY AMIGA BOARD IS** (owner request, 2026-11-18; `IcPinouts`, its header names
every source): the 68000, Agnus (the A1000's 8361/8367 DIP-48, the A500's Fat Agnus 8370/8371 and 8372 in their PLCC-84 - pin 41 differs;
the 8375 and 8372B are none), Denise 8362/8373, Paula 8364, Gary 5719, the 8520 as the 6526, the 27C400 the rev 6A's ROM socket takes,
the RAMs, the MSM6242, MC1377, MC1488/1489, LF347/TL084, LM2901/LM339 and the A1000's 74374, 74399, 74393 and 51. **A 74-series number
whose families differ in their pins is matched by its family too** (`IcPinout.Families`, `ChipNames.SeventyFourFamily`): the 74LS51 is
another pin-out than the 7451's and 74S51's. The Kickstart mask ROMs have no datasheet and are matched by no part number. **A user's Excel-era draft takes the pinouts its published board was converted with, in the
  draft and its base** (`ConversionPinouts.FromPublished`, `DraftConversion`): a draft sends its whole pin list, and without them it read as
  every pin removed.
- **RELEASED 2026-11-23**: CRT 4.0.0, the live service switched to the 4.0 trees (server 12.1.0, API 2) before it and
  updating itself from CRT's releases since, the live trees converted the day before, the Wiki's 4.0 pages pasted and
  the fourteen it no longer has deleted (`Assets/Wiki/README.md`, "Pages removed at CRT 4.0").

### External integrations (`Handlers/`)

- `Online/OnlineServices` - the manifest and the data sync; its four manifest-validation predicates
  are a trust boundary and are tested. Every request names its CRT (`User-Agent: CRT <version>`).
- `Online/UpdateService` - Velopack against GitHub Releases; `UpdateChannelFilter` decides which
  release stages the ALPHA/BETA checkboxes admit, applied BEFORE Velopack ranks the feed.
- `Oscilloscope/IScopeClient` - the seam the Oscilloscope tab's sequencing takes; `ScopeScpiClient` is
  the untested TCP boundary. `ScopeCommandResolver`/`ScopeValueMapper` turn the master workbook's
  command strings into scope interactions. **One ping late is no oscilloscope gone** (`ScopePresence`; owner report, 2026-12-02: each
  ended the session, 3% of them on a busy PC): four in a row, and never while it is talked to or answered within 3 s. **Whether there is a
  session is ONE rule, `TabOscilloscope.HasSession`**, the title's - the commands asked the pings too, and refused everything until the
  first was answered. **A command left unanswered ends the session and automatic connecting brings it back; only "Try it" holds that
  back** (`HoldAutomaticConnectIf` - connecting would send the command it tried again and again; owner report, 2026-12-04: a deep capture's
  live reading held it too, and the window stayed "not connected" until "Connect to oscilloscope" was pressed). **Every session failure
  names the last command sent** (`IScopeClient.LastSent`, `ScopeFailureWording`), so the log says what the oscilloscope did not answer.
- **"My scope is not listed" is an editor** (CRT 4.0 step 5's slice 5b, 2026-10-29;
  `TabOscilloscope.ModelEditor.cs` - the plan: "start from a similar model and edit each command with
  Try it, then run the full test suite"): a model of the user's OWN made from the one shown
  (`OscilloscopeModelRules.CopyOf` - every value, under a name no other model has, capitals aside:
  the drop-downs pick a model by name), kept in `OwnOscilloscopeFile` beside the settings, never the
  synced data. Every value is `ScopeModelFields`' (the main file's own key for it; a new value of the
  entry needs a field - `ScopeModelFieldsTests` counts them). **A model's values are mapped ONCE**
  (third review, 2026-10-29: four copies - `From`'s list, the resolver's switch, the editor's setter
  switch, the reflection): `OscilloscopeModelValues` (name <-> row property) is the map - the fields
  read and write by key (`Get`/`Set`), `OscilloscopeEntry.From` copies every row value by property
  name and answers `ValueOf(name)`, which `ScopeCommandResolver.GetCommandText` reads for a command's
  field (`OscilloscopeEntryTests` fails on a row value the entry lacks). A box is SAVED AS IT IS LEFT or on Enter
  (`DataManager.SaveOwnScopeModelsAsync` - listed at once, written off the UI thread, the latest list
  last), Escape puts it back, a setting CRT could not use is held back with its reason. **Try it**
  (`ScopeCommandTrial`) sends the command as typed over the tab's session: a Set command sets the value
  the scope HAS (read with the model's Read command first), a command that answers nothing is followed
  by the model's Finished and Last error (a non-zero error number = not taken), a query that does not
  answer in 10 s drops the session. **Its box is framed by what came of it** (owner request, 2026-11-07: "have the
  entire input field border in red (and green if OK)"; `TextBox.TrialPassed`/`TrialFailed`, `ShowTrialMark`): green taken,
  red not - by "Try it", by "Run full test suite" (each command as it runs, `NoteSuiteCommand`) and by a palette sent
  while the suite runs; no frame for "trying" or "not connected", and the frame goes once the box's value changes or
  another model is edited. **The editor's own refresh of the drop-downs keeps the connection**
  (`thisKeepsSessionThroughListRefresh` - connect with the similar model, try your own at once; the
  TCP port typed stays, the model's is not written over it); choosing another model closes the editor.
  **At every launch a model published under an own model's name takes it over** - exactly the same, the
  own copy goes; different, it stays as "<model> (my version)" (`OscilloscopeModelRules.Reconciled`,
  the file written back). **An own-models file that could not be read is NEVER written that run**
  (`DataManager.OwnScopeModelsProblem`, from `OwnOscilloscopeFile.LoadOrFind(..., out notWritable)` - a
  file broken or held, or 3.x's search not made): "Create model" says why and saves nothing (code
  review, 2026-10-29: its first save replaced the unreadable file with the one model). **What is held of
  the file - list, problem, read - is forgotten only where the FILE changes** (`UseOwnOscilloscopesPath`,
  from `LoadFrom`/`InitializeAsync`), never at a reload's start (second review: a failed read looked like
  another file there, the problem was lifted, and a model made during the data check was written over
  it). **ONE RULE carries the rest: the list changes and the file is written only once the file was
  READ WELL** (`_ownScopeModelsReadFrom`; a file not read yet - no main file at launch - is refused too,
  `OwnScopeModelsNotReadYet`). So `LoadOwnScopeModels` is three steps (third review: a reference check
  and a held-list juggle went): the file read only while no read went well (nothing can have changed
  since, so the read simply becomes the list); reconciled under the lock WITH THE LIST HELD NOW (an edit
  made meanwhile is reconciled, never undone); written back by the save's own write
  (`WriteHeldOwnScopeModels`, under the one gate - the latest list, in turn). **The published models stay
  listed until the new main file is read** - only one that cannot be read takes them out
  (`NoPublishedScopeModels`). **As soon as a load lists the models the tab follows**
  (`DataManager.ScopeModelsListed`, raised on the load's thread, subscribed by `Main.StartAsync` only and
  posted to `TabOscilloscope.FollowScopeModelsReloaded` - not after the whole data check; fourth review,
  2026-10-29): drop-downs made again keeping the session - unless the selection lands on another model
  than the one shown, which ends it - an own model shown follows ITS rename
  (`DataManager.OwnScopeModelRenamedTo`, from `Reconciled(..., out renamed)` - never a guess from a
  name's start), an editor whose model was taken over closes and says so. **An action on the model
  edited follows first** when no own model has its name any more (`EditedModelRowFollowingReload` - a
  box left, a name, Try it, a send), so a change typed in between lands in the renamed model. A
  delete the file did not take puts the model back and says so (`PutBackOwnScopeModels`). **The TCP port
  box follows the model shown** - picked, made, or its "Network port" changed - **except while a session
  is open**, which the box's change would end.
- **"Submit this model" sends an own model in for everybody** (slice 5b's second half, 2026-10-29;
  `TabOscilloscope.ModelSubmit.cs`, `SubmissionClient.SubmitOscilloscopeModelAsync`; the plan: "Submit
  this model sends it to the administrator's queue ... a new kind of submission on the server"). One
  request, `POST /api/submissions/oscilloscope-models`: the model's values keyed by the MAIN FILE'S OWN
  NAMES (`OscilloscopeModelValues` - a dictionary key is never put through the naming policy), the
  address as `ContactAddress` chooses it (signed in on the Maintainer tab: the account's, read only,
  sent WITH the token - a session the server ended meanwhile is then taken as that address, as the
  Submit dialog's), a message, and whether "Run full test suite" went through on the model AS IT IS NOW
  (`OscilloscopeModelValues.Fingerprint` - CRT.Data, every value - of the row the run's entry was made
  from, `OscilloscopeEntry.Row`; set at the end of a full run, said at once in an open send panel - a
  change since makes it not so; told, decides nothing). Every check is `OscilloscopeModelRules.SubmissionProblems`, asked by CRT before it
  sends and by the server when it takes it (a command is one line; a value name the server does not
  know is refused; Identify is needed). Sent, the editor says when (`UserSettings.OscilloscopeModelsSent`).
  **Its panel, "Submit this model for everybody", is ALWAYS shown under the editor, "Submit" in it** (owner request,
  2026-11-07: "please always do show this panel and have the 'Submit' button inside of that panel"; no open or
  Cancel button any more - "Run full test suite" and "Delete model" stay where they were).
  **The administrator decides on the Management screen's "Oscilloscope models"** (its tab padlocked;
  `OscilloscopeModelsView`, words `OscilloscopeModelsDisplay`): each model a card - sender in bold, the
  suite line, the message, every value beside the published model of its name, the changes marked -
  with Publish and Reject (a reason needed, mailed). The server's side is "Oscilloscope models sent in"
  under the contribution service below.
- `MiniPro/` - `IMiniproRunner` (`MiniproProcessRunner` spawns the bundled `minipro.exe`, Windows
  only; `MockMiniproRunner` simulates). **The demo mode proves nothing about a test's vectors** -
  `MockMiniproRunner` passes whatever they say. The IC test catalogue (`MiniPro/IC tests` in the 4.0 tree -
  `Assets/Data/MiniPro/IC tests` - and `Generic shared files/MiniPro/IC tests` in the Excel tree, read by
  released 2.5.0 too) is proven by `IcTestCatalogueShippedDataTests`: every runnable
  logic part against its datasheet model (`LogicIcReferenceModels`, typed in from the datasheet, never
  from the vectors) and through `IcTestService` against a simulated T48 (`SimulatedT48Runner`, the
  bundled minipro's two-pass pull-up/pull-down test) - a good chip passes, one broken pin fails. **A
  new runnable part without a model fails the suite.** Only add a part nobody can try on hardware
  when it uses what the shipped tests already use (driven inputs, outputs read as L/H/Z, fixed roles).
  A pin may swap between driven and read (the 4066's two directions) only across a step
  where nothing on the chip can drive it: the suite checks every mix of each two neighbouring vectors,
  the last-to-first wrap included (the T48 runs the whole list twice). A SEQUENTIAL part's test
  (74LS74, 74LS373, 74LS193, 556 - `ChipInSocket`) must read the same from any power-up state, with
  every plausible clock-pulse shape, and in every order of one vector's pin changes; the T48's "C" is
  played as high-then-low, the only shape the manufacturer's own 74193 test in minipro's DB agrees with.
- `Security/ExternalTargetLauncher` - **the only sanctioned way to open an external link or local
  file**: HTTP/HTTPS/mailto, or a local path inside the data root with an allowlisted extension.
  **A place that says nothing of its own when opening fails calls `OpenOrSay`** (an error on the "Something went wrong"
  card, named by `ShortNameOf` - never the folders of a path); one that says it itself keeps `TryOpen`. **"Reveal" on
  Windows is the shell's `SHOpenFolderAndSelectItems`**, on a thread of its own (owner report, 2026-11-07: explorer.exe's
  "/select" opened the folder without the file selected the first time), "/select" only when the shell refuses. The
  Maintainer tab's saved files open through it too, rooted at `OpenedFiles.Root`
  (`AppConfig.MaintainerOpenedFilesFolder`, the user's own app data folder, never temp; `OpenedFilesTests`
  holds the two lists together, and a `.kicad_pro` opens as JSON). What an earlier CRT left under
  `<temp>/CRT/Maintainer` goes at each open (`OpenedFiles.SweepEarlierRoot`) - through no linked folder and
  only folders named by a GUID, that place being possibly another account's.
- **QuestPDF**: used under its Community licence (free under $1M revenue - a condition on any fork).
  `WorkbookPdfExporter.ConfigureQuestPdf()` (called at launch, and by the tests) sets the licence and
  flips 2026.9.0's font defaults back (`UseSystemFonts` on, no throwing on missing glyphs or families,
  no detailed layout errors). **Check QuestPDF's release notes on every bump.** The icon font is
  referenced by its family ("Font Awesome 7 Free") at weight 900.

## The contribution service (`server/src/CRT.Server/`)

An ASP.NET Core minimal-API service on the project owner's AlmaLinux box, reached through Apache at
`/api/`. **Installing and running it: [server/src/CRT.Server/INSTALLING.md](../server/src/CRT.Server/INSTALLING.md)**
(the systemd unit ships as `crt-server.service`). The agent builds; the project owner deploys by hand.

**The shape to keep: endpoints are a RIM, flows hold the decisions.** `*Endpoints.cs` reads a request
into plain values, calls one `*Flows` method, and maps the verdict onto a status code - nothing else.
Every rule lives in a pure class taking its stores and mailer as arguments, tested against fakes.

Load-bearing, and easy to undo by accident:

- **The status codes are the security design.** A password reset always answers 202 (registration did too, while it was
  open - it answers 403 since 17.0.0); login answers 401 with no reason. A 409 for a taken address is an enumeration oracle.
- **The rate limiter runs BEFORE the Argon2 hasher** (~128 MiB per verification).
- **A request body's size limit is written on its ROUTE** (`.WithBodyLimit(...)`); everything else
  gets 64 KB. `RequestBodyLimitsTests` builds the real route table and fails on a body-reading route
  missing from its list.
- **Only token HASHES are stored** - sessions, verification and reset links, submission tokens.
- **Every mail is HTML with a plain-text copy, written ONCE as `MailBody` blocks** that HTML-encode
  every run - no template writes markup. Each greets by the account's name and ends with the contact
  line. The BETA check box is named through `ConfigurationWording`.
- **`SubmissionPathRules` is the single path-containment rule** (resolve, then check containment).
  Every write path and the maintainer's file read go through it.
- **Two operations are irreversible**: a publish (`ApprovePublishFlow` - no revision history is
  kept; the order of its checks is the design) and deleting a board (`BoardDeletionFlow` - held to a
  fingerprint; refused for a board an older master lists or with a file another board uses; the
  record is deleted LAST so pressing Delete again finishes).
- **Two roles, authority PER BOARD** (owner decision 2026-09-25): an ADMINISTRATOR
  (`accounts.is_administrator`, granted only by hand in SQL) reviews and publishes everything and
  assigns maintainers; a MAINTAINER is an account in a board's pool. The question is always
  "administrator, or in THIS board's pool" - `ReviewAuthority`, given a `ReviewAccess` loaded per
  request, so removal and locking bite on the next request. **An administrator may also be in a pool**
  (owner request 2026-10-05) - to be named as a board's maintainer; the row never counts as the
  maintainer half of a two-person approval (`CanGiveMaintainerApproval`) and gets that board's mail
  once (`SubmissionRouting`, deduplicated by address).
- **A submission REPLACING a shared file needs two approvals** - a maintainer of the board AND the
  administrator, for BETA and again for stable; adding a new shared file needs one. `ApprovalRules`
  (CRT.Data) is the rule and its `ApprovalStatus` travels to the Maintainer tab, so the button cannot
  promise a publish the server would not do. It is decided from the tree as it is NOW, not the stored flag.
  **The CRT 4.0 tree has no shared files**, so there it never applies (see "The CRT 4.0 data tree").
- **Publishing is TWO stages**: Approve writes BETA; "Publish to stable" copies a BOARD from BETA
  (`ProductionPromotionPlan`/`ProductionPromoter`/`ProductionPromotionFlow`), only bytes already in
  BETA, refused if BETA moved since the maintainer looked. Both stages take the one `PublishLock`. Off
  until the three `Production*` settings are set. **For now ONLY ADMINISTRATORS publish to stable**
  (owner request 2026-10-05; `ProductionPublishingAdministratorsOnly`, true unless set, asked through
  `ReviewAuthority.CanPublishToProduction`): a maintainer's publish is refused with CRT.Data's
  `StablePublishing` sentence, their plan carries it (so CRT greys the button out), their rows never
  `AwaitsYou`, and a shared-file replacement needs the administrator alone. Push back and Reject stay
  theirs. **Do not remove the setting or flip its default without being asked.**
- **One submission in BETA per board** (owner decision): an approval is refused while the board
  waits for stable (`OneSubmissionInBeta`), on only when stable publishing is configured. A board
  copied to stable BY HAND is recognised and recorded (`RecordIfProductionAlreadyHoldsAsync`).
- **Push back and Reject are held to what the confirmation showed** (code review, 2026-11-02):
  `BetaRollbackRequest.ExpectedBetaContentHash`, from the rollback plan's own `BetaContentHash`. Optional,
  so an older CRT gets the old behaviour; BETA moved answers 409, and the tab reads the lists again.
- **"Push back to queue" rolls BETA back to stable's state** (`BetaRollbackFlow`), per board - it
  returns EVERY submission merged since the last promotion to the queue, so its confirmation names
  them all; "Reject" on that screen is the same rollback. It works because merged submissions keep
  their blobs. "Never promoted" is the board's RECORD, never an empty folder. Recorded as `returned`
  (`submission_beta_returns`). Paths are ORDINAL.
- **A maintainer's edit of a BOARD goes straight to BETA through the ordinary approval**
  (`BoardEditFlow`: a submission from the account, then `ApprovePublishFlow.ApproveAsync`). **Do not
  give it a path that writes BETA by itself** - the approval keeps every rule.
- **Automatic removal stays inside the board's own folder** (`AutomaticRemovalScope`) - and, in the
  CRT 4.0 tree, takes the stored files (`Files/...`) no board lists any more; a removal is always from
  a list the approver was shown (`FileRemovalPreview`, 409 if it differs). `DataTreeUsage` is the one
  rule for what a tree uses - a change may only make it keep MORE; a folder CRT reads by name must be
  in `FoldersReadByName`; a board workbook is read at its spelling ON DISK; a main file listing a
  board whose board file is missing makes the tree INCOMPLETE, and an incomplete tree removes nothing.
- **A served file is REPLACED, never opened for writing, and every folder is checked FIRST**
  (`FileReplacer`, `VerifiedFileCopy`, `TreeWriteAccess`) - the project owner copies data in as root.
  `FileReplacer` tries the rename again for a moment while the target is held open (Windows refuses
  it; CRT reads drafts on the UI thread while they save off it) - `MoveOver`, 8 tries 25 ms apart.
  The highlight file is written only when its CONTENT changes. Every blob is re-verified before a
  publish writes anything.
- **The revision date and the "# Hardware:"/"# Board:" caption are the SERVER's** at both stages
  (`PublishMerge`); `BoardDataCaptionTests` fails on a `new BoardData { ... }` naming neither. Do not
  make the client stamp a date.
- **A file of no bytes is refused, whatever its type** (owner decision, 2026-11-02: "Refuse empty files";
  `SubmissionFileRules`, code `file.empty`, one sentence on every side): at create and at an amendment on
  what a manifest declares (size 0 or the hash of no bytes), at finalise and the publish on the bytes
  (`MatchesWholeFile`; `Matches` still takes an empty text file, for a feedback attachment). CRT says it per
  file before anything is sent (`HashFilesAsync`), on the table's cell (`BoardFileState.Empty`), and as a
  file is added (`DraftPickedFiles.EmptyFiles`, `KiCadFolderScan.Empty`). No published file is empty, so
  nothing is exempted.
- **"The address is verified" is said only of an address that is** (owner decision, 2026-11-02):
  `ReviewContributorFacts.SignedIn` is a verified account found (`ContributorHistory`), as a model's is.
  Anybody can register under anybody's address, and `LoginAsync` asks nothing of verification.
- **WHICH files a submission may carry is `SubmissionFileRules`**, run at create AND in `PublishPlan`;
  `SubmissionRulesShippedDataTests` runs every rule and the publish plan over every shipped board as
  the 4.0 converter writes it - do not loosen a rule to pass it. KiCad data travels by `SubmissionKiCadFiles` (in 4.0: the names under "KiCad data/" a
  board lists). "Already held" includes bytes the published tree stores (imported at create - in 4.0
  found by checksum, `PublishedBoardFiles.FindStored`). **A KiCad STRAGGLER** (a type CRT does not
  read, in "KiCad data" - the converted trees' `KiCad-traces.json` and one `.sch`) is admitted only as
  the published board's own bytes, so finalise's content check passes it (`SubmissionKiCadFiles
  .IsStraggler`, in `MatchesWholeFile`; code review, 2026-10-25 - those boards could not be changed at
  all); the shipped-data test content-checks every KiCad file a submission carries, not only cited ones.
- **A newer submission from the same contributor replaces the older one** (`withdrawn`, only if still
  pending and never amended). **One that stays - amended, or with the first of two approvals - is
  named on its queue row and detail** (`ReviewQueueEntry.NewerSubmissionId`/`NewerSubmissionUtc`,
  `SubmissionReplacementRules.NewerFromSameContributor`; owner decision, 2026-10-13) and said in the
  Maintainer tab's amber panel - the rule is kept, the reviewer is told.
- **A new board's creator becomes its first maintainer** (owner request, 2026-10-13;
  `NewBoardMaintainerFlow`, run by the approve route when `ApproveOutcome.CreatedBoard`): the account
  the submission was SENT WITH (signed in) goes into the pool; a typed address with no account gets the
  administrator's own kind of invitation (worded for the creator); **a typed address that HAS an
  account makes nobody maintainer** (code review, 2026-10-13 - nothing proves the sender owns it, and
  the invitation that would is refused for it); an unverified or locked account is left alone. The approver is named on the pool row and the audit, and
  told the outcome (`ReviewDecisionAnswer.MaintainerNote`). It runs after the publish and never fails
  it. "Create board"'s `NewBoardMaintainerWindow` is the agreement this acts on.
- **A model's queue entry says `SignedIn` only for a verified account found** (code review, 2026-11-02):
  the card says so or says the name and address were typed in, and words the test suite as what the
  sender's CRT reported (`OscilloscopeModelRules.SuiteReportedPassed`, shared with the mail), never green.
  The models on show follow the queue's count quietly, and on screen are read at every full check whatever
  it says - a model replacing another leaves it standing (`FollowWaitingCountAsync`; no card made again for a
  read with nothing new, `OscilloscopeModelsDisplay.SameModels`) - never under a reason being typed.
- **Oscilloscope models sent in** (server 4.2.0, migration 0024, 2026-10-29; `OscilloscopeModelFlows`,
  `OscilloscopeModelEndpoints`, `AdminEndpoints.OscilloscopeModels.cs`): a NEW KIND of submission with a
  table of its own (`oscilloscope_submissions`) - nothing of the board pipeline applies. Sending needs no
  account (a typed address, or the signed-in account's), is under the contributor routes' SENDING limit,
  and at most `MaxPerAddress` (10) a day per INTERNET CONNECTION (`ConnectionOf`: an IPv4 address, an
  IPv6 /64 - all that is stored; the refusal says "internet connection", never "this address"),
  **counted and kept as ONE step** (`SendGate` - the service is one process; third review, Security: a
  burst all counted under the limit), and **at most `MaxWaiting` (100) wait at once from everybody**
  (fourth review, Security: a whole IPv6 prefix holds thousands of /64s, each model mailed to every
  administrator); **names are matched by `OscilloscopeModelRules.SameName`, never the table's collation**
  (utf8mb4_unicode_ci ignores accents - the store selects and filters in C#); a newer model of the same name from the same contributor - the
  same account, or WITHOUT one the same typed address AND connection (an address alone is no proof) -
  marks the PENDING one `replaced`; the administrators are mailed. What is stored is cut by `BoardViewRules.Clip`, the one
  rule (never half a character - utf8mb4 refuses one; the sign-in's user agent too). **The administrator
  alone decides** (the `/api/admin` group). **Publish writes the BETA and the stable main files AT ONCE**
  (owner decision 2026-10-24: "published with one click"), as "Order of boards" does - in place of the
  model of its name (`MasterListing.PutOscilloscope`; only a CRT 4.0 main file takes one), each changed
  tree's manifest rebuilt (`BoardOrderFlow.RebuildAsync`), under the `PublishLock`; BETA first, never
  rolled back. **A stable source that could not take the model leaves it IN BETA**
  (`OscilloscopeModelStates.InBeta`, a state of its own - no migration, the column is a VARCHAR):
  still listed (`inBeta` on its queue entry, the card offering Publish alone), the BETA write audited,
  its contributor not mailed yet, never replaced by a newer copy, and **never rejected** - it cannot be
  taken back out of BETA; Publish again finishes it (BETA, holding it, writes nothing) - code reviews,
  2026-10-29: marked published the retry was refused for good, left pending a Reject or a newer copy
  took it out of the list while BETA kept it. A manifest not rebuilt is said in `Problem`, and the
  contributor's mail then promises no next launch. What was written is recorded published (or in BETA)
  even when a newer copy marked it replaced meanwhile (`DecideAsync(evenIfReplaced)`, `MarkInBetaAsync`).
  **A publish that writes BETA settles every OTHER copy of its name still in BETA** - replaced, out of
  the list (`ReplaceInBetaOfNameAsync`; third review: its "Publish again" wrote older commands back over
  the newer model in both trees) - once both trees are written, guarded (a database failing there fails
  nothing written), and a copy ANOTHER contributor sent is mailed (`OscilloscopeModelSuperseded`). The
  administrator's answer promises the next launch only as the mail does (manifests rebuilt). **Reject needs a reason and takes the `PublishLock` too**, so no
  decision lands in the middle of a publish. The contributor is mailed either way; no mail fails what it
  follows. A reason typed on a card outlives a decision on another (`OscilloscopeModelsView.ShowModels`).
  **The models waiting are the administrator's work**: `GET /api/review/queue` carries
  `OscilloscopeModelsWaiting` (`OscilloscopeModelFlows.WaitingForAsync`, 0 for anybody else), counted in
  the tab's badge and on the Management button - "hide the tab while no work is waiting" hid them. The data
  reset counts, shows, fingerprints and deletes the table like the submissions. `contact_email` is
  VARCHAR(320), as every email column (`EmailColumnsMigrationTests`).
- **The Boards screen is for every maintainer, every board** (`CanReviewAnything`) - do not narrow
  WHICH boards without asking. **The ADDRESSES in it are narrowed** (`CanSeeAddressesOf`): a new field
  carrying a person must follow `AddressesHidden`; the flow's test serialises the whole answer and fails
  on any "@".
- **A board's history** comes from its submissions and the audit rows naming it - a new kind of
  event needs its audit subject to be the board id and a place in `BoardHistoryRules.ShownActions`.
  What a submission changed in BETA is recorded AT the publish (`submission_changes`).
- **Usage data**: board views (`crt_board_views`, one row per view, names from the published master,
  no address or identifier; local-network views counted while `CountLocalNetworkBoardViews`), API
  usage (`crt_api_calls`, per day/route pattern/version, counted before the version gate), and the
  launch check-in (`crt_update`, a table no migration creates - so the test instance's database needs one made
  by hand, as a pre-release checks in there since 2026-12-14 - written as CRT 2.x always had it -
  **but with NO ADDRESS since server 23.2.0** (owner decision, 2026-12-12: option C - "remove the IP
  address from the 'ping home' feature"): `ipaddr` empty, CRT 4.1 checking in once a day
  (`UserSettings.LastCheckInDay` - the SERVER's day, Danish time, `CheckInContract.DayOf`) **at launch and on every later
  day it is left open** (owner request, 2026-12-12: a CRT never closed, its computer sleeping at night, counted on its first
  day alone; `OnlineServices.CheckInEachDayWhileRunningAsync`, a look every `AppConfig.CheckInLooksAgainEvery` (15 min) that
  logs nothing unless a check-in is due - **never a timer set for midnight: .NET's timers count only the time the computer is
  awake**, so one set before a night's sleep fired hours late; no look sends in the half hour either side of Danish midnight
  (`AppConfig.CheckInLooksKeepFromMidnight`) - neither day's check-in - as a clock some minutes fast had the first look after
  its midnight counted on the server's old day every night, a slow one the other way, and the old day's sent after midnight was
  counted on the new one;
  an unanswered check-in said in full once a day, one line after; a day number the settings could not keep tried once a day,
  as each try writes the settings; a look about to send reads the settings file again, `UserSettings.ReadCheckInOnDisk`, and
  takes another copy of CRT's check-in or day number of the day; "Send anonymous usage statistics" unchecked there is looked for
  at EVERY look - the settings file read only while the marker is there - and taken, the board views waiting thrown away and the
  "Configuration" tab's box shown as it is when the tab is next shown; so two copies left open count once and an opt-out in one
  holds in both) and the server counting a
  sender's repeats once a day in memory, and at most `MostSendersPerConnection` (3) senders from one internet connection (an
  IPv4 address, an IPv6 /56 - a household's, as the collections count it) a day
  (`CheckInsCountedToday` - code review, 2026-12-12, Security: what a check-in says of itself is the sender's to choose),
  **a CRT 4.1 check-in counted by its DAY NUMBER** (owner request, 2026-12-12, server 23.3.0: `CheckInContract.DayNumberField`,
  random, new each day, kept in CRT's settings by `UserSettings.CheckInDayNumberForAsync` so a retry sends the same - none when
  the settings cannot keep it - and let go of once the service answers (`NoteCheckedIn`) or usage statistics are unchecked, as
  the settings file can go out with feedback; NEVER stored by the server), so two identical computers behind one connection are
  two, an older CRT's by connection and setup,
  so a row is one installation in use on its day - the Fun facts page
  (`UNIQUE_CHECKINS` in its `charts.php`) and the `crt_statistics` job (`/root/scripts/crt_updatestat.php`,
  every five minutes) count a row with no address as one and an older row by its distinct address per
  day; a new reader of `crt_update` counts the same way, never `COUNT(DISTINCT ipaddr)`). **Every sender's country comes
  from `helligsoe.ip_country` on the box** (`CountryTableLookup`; dennis.dk's monthly DB-IP list, IPv4
  only, a `SELECT` grant on that one table) - never an outside service, so no address leaves the
  box; DB-IP's CC BY 4.0 asks for credit where countries are shown. **"Send anonymous usage statistics" (CRT 4.1, the
  "Configuration" tab) is an opt-out** - unchecked, neither the check-in nor a board view is sent - kept in the settings AND
  in `<settings>.no-usage-statistics` beside them (`UserSettings.SendUsageStatistics`): CRT 3.x and 4.0 drop a setting they
  do not know as they save. **The promise that no address is kept needs Apache's access log to leave out `/api/usage/` and
  `/app-checkin/`** (INSTALLING.md, step 8) - a new usage route goes in that `SetEnvIf` too. Feedback is saved under
  `FeedbackRoot` (group-writable, capped by `FeedbackMaxStoredBytes`) and mailed from the service with
  Reply-To the sender.
- **The data reset** (Account > "Reset contribution data", `DataResetFlow`): one transaction, DELETE
  never TRUNCATE, never the data trees, `crt_update` or feedback; only while `AllowDataReset` is true.
- **Database migrations are append-only code** (`Migrations/*.sql`, copied with the publish): the
  runner refuses to start on a changed applied file (even a comment), a gap, an out-of-order number or
  a missing applied file. **Never edit an applied migration** - not even to reword a comment.

## Decisions on record, and accepted risks

Settled by the project owner; do not reverse or "fix" without asking.

- **No two-factor sign-in** (TOTP deferred 2026-09-25). A stolen maintainer account can publish to
  that maintainer's boards (BETA, and stable if they may) with a password as the only factor.
  Mitigations: per-board authority, only bytes already in BETA reach stable, a shared-file
  replacement needs the administrator too, a mail to the administrator on a maintainer's stable
  publish, the audit trail.
- **A stolen session token can change the account's address and password** (2026-10-03: no current
  password asked, "as I see it as you are already logged in"). Mitigations: the old address is mailed,
  other sessions are signed out, the token is DPAPI-protected on Windows.
- **No publish history is kept.** A bad publish is recovered by a corrective publish or the project
  owner's backups. Do not build a revision store without asking.
- **Images are signature-checked, not decoded** on the server (decoding needs an imaging library).
- **Blobs of merged submissions are kept for ever**, so the next edit uploads only what changed.
- **No administrator feed or anomaly alerts** - the audit rows exist; nothing renders them yet.
- **EPPlus licensing**: "Use EPPlus for now, and I WILL take this later" - do not swap the library.
- **Open, not decided**: a fact affecting several boards is several submissions (no cross-board
  submission); two contributors editing the same component - the later approval wins, with nothing
  more until it demonstrably hurts.
- **Backups**: the design assumes both data trees and the database are backed up and restorable.

`Assets/NewContributeStrategy.md` (the phase plan this pipeline was built from) was deleted on
2026-10-05 as finished. About 110 code comments still cite it ("Phase 4, task 3", "session 2c") -
those refer to its last version in git history (`git log --all -- Assets/NewContributeStrategy.md`).

## Installed CRTs keep working

**Every CRT ever released stays installed, and must keep working** (owner request, 2026-10-04). The
server is always the newest party, so the SERVER bends: there is one API, no `/api/v1` beside
`/api/v2`, and it only ever grows. Where a CRT truly cannot be served any more, it is TOLD so in words.

**It protects what a RELEASED CRT uses - never a pre-release** (owner decision, 2026-10-04). Anything
only `-alpha.N`/`-beta.N` builds use is changed IN PLACE, with CRT's side changed in the same session.
**So the first question about any API change is "does a RELEASED CRT use this?"** - is it in a
`crt-*.txt`, or one of the addresses CRT 2.x posts to (the check-in, feedback, the old contribution
upload - held by their own contract tests)? No: change it freely. Yes:

- **Add, never rename or remove.** New optional fields, new answer fields, new routes; a missing new
  field means the old behaviour.
- **A new meaning is a new route.**
- **A new REQUIRED request field, a narrower rule, a new member of an enum an answer carries** - each
  is a break.
- **The server ships before the CRT release that needs it.**
- **Readers ignore what they do not know** (`ReviewApiContract.WireSettings` skips unknown fields;
  never `UnmappedMemberHandling.Disallow`).
- **The data trees are an API too**: add sheets and columns, never rename or drop what an older
  reader looks for.

**The machinery:**

- Every request names its CRT (`User-Agent: CRT <version>`); CRT.Data's `CrtVersion` orders versions.
- `ClientVersionPolicy` can answer a CRT older than a minimum on `/api/submissions` or the Maintainer
  tab's routes with **HTTP 426 and `ClientOutdatedAnswer`**. **No minimum is set.** The check-in,
  feedback, board views, health and the old contribution address are **never** refused
  (`ClientVersionPolicyTests` fails on an unclassified new top-level route).
- **The API REVISION tells a CRT it is too old**: `ClientVersionContract.ApiRevision`, sent as
  `X-CRT-Api-Revision`; a LOWER revision on the gated routes gets the same 426. **`ApiCompatibilityTests`
  raises it for you**: `api-revision-<N>.txt` holds what a CRT built for revision N may use (written
  the first time, grown as the API grows), and a change that breaks it fails until `ApiRevision` goes
  up. Raise it by hand for what the surface cannot see (a new meaning, a newly required field). Each
  raise is a MAJOR server bump. **While nobody but the project owner has connected to a revision, it is
  not raised** (owner decision, 2026-11-01: "no one (other than me) has ever connected to API version 2,
  so keep it on 2 for now"): its `api-revision-<N>.txt` is brought in line instead, and the turn summary says so. `GET /api/health` and Account > "Server version" show both revisions.
- **CRT shows the server's words** (`ApiRefusal.Read`; `ReviewApiClient.WithServersWords`).
- **An outdated CRT gets "CRT has to be updated" over the Contribute and Maintainer tabs, which cannot
  be closed** (owner request, 2026-10-09; `Main.UpdateRequired.cs`, `AppUpdateRequirement`,
  `UpdateRequiredOverlay` in `Controls/`). Once either is in use - contribution in use (a draft, or
  unread news on something sent) or the Maintainer tab on (`AppUpdateRequirement.AsksServer`), at
  launch or later - CRT asks `/api/health`'s `ApiRevision` once: a higher one covers BOTH tabs. Nobody
  using neither is asked - but a board's first draft (`Main.EnsureDraftAsync`) and "Add a new board"
  ask it FIRST, awaited, when nothing has yet (`AskApiRevisionBeforeFirstDraftAsync`), or a machine's
  first draft opens under the cover that follows. **Whether a tab is covered has ONE record each**: the Maintainer tab reads its overlay
  (`IsUpdateRequiredShown`), and the minute submission check stops on `AppUpdateRequirement`'s Drafts
  reason - never a flag of their own beside it. Any 426 either
  client meets raises `ApiOutdatedSignal` (in `SubmissionClient.SignalIfOutdated` - every refusal it
  reads, the discard notice's too - and `ReviewApiClient.StatusFailureAsync`) and covers only THAT
  area's tab - a minimum version is per area - then the revision is asked again. Never lifted while
  CRT runs; the overlay's one button installs the update found or opens the releases page. The
  signal is a static event only `Main.StartAsync` subscribes to, so a test driving a client into a
  426 leaks nothing. It is not a second `BusyOverlay`: it covers one tab on purpose, though both
  fade and take keys through `OverlayCover`. **Installing an update asks about unsaved table edits
  first** (`Main.ConfirmLeavingTablesAsync`, shared with quitting): Velopack's restart exits without a
  Closing event. A covered Maintainer tab asks without a Save (`LeavingUpdateRequired`); a covered
  Contribute tab gets nothing new - no first draft is made, and "Add a new board" makes nothing - while
  another editor's change (the label editor's, say) still saves, onto the draft held in memory (`DraftEdits`).
- **When CRT.App's `InformationalVersion` is a release (no `-`), the surface must be frozen as
  `crt-<version>.txt`**: the first test run writes it and fails once - commit it with the release.
  **Never edit a `crt-*.txt`**; put the field or route back instead. A break the owner decided on goes
  in `allowed-breaks.txt` with its reason. A `crt-<version>.txt` for a version not yet PUBLISHED may be
  rewritten.
- **Every answer with data in it is a named CRT.Data record** (`*Answer`/`*Response`, or listed in
  `ApiSurface.OtherAnswers`) - an endpoint may write an anonymous object only to carry `message`,
  `error` or `errors`.
- **CRT 2.x's contribution upload is answered, not 404'd**: `POST /api/legacy/contribution` gives the
  426 `OUTDATED_VERSION 3.0.0 - ...` text 2.5.0 and later understand. Apache forwards the old address
  (`/app-contribution/api/`) to it, as it does `/app-checkin/` and `/app-feedback/` (INSTALLING.md).
- **The server counts which CRT version calls which route** (`ApiUsageCounter`, Account > "API usage").

**Retiring a route a released CRT uses** (owner decision, 2026-10-04; nothing before 3.0.0's release):
API usage is the evidence; the owner decides per route, never for the Forever routes; the route stays
MAPPED and answers 426 (`ClientVersionContract.Outdated`), never 404; what it carried goes in
`allowed-breaks.txt` with the reason; a MAJOR server bump names it.

## CRT.Server's version is YOURS to bump

**The project owner bumps CRT by hand. They do NOT bump CRT.Server** - they asked (2026-09-26) for it
to be handled for them, because it only has to be visibly versioned so a deployment can be identified.
When you change the server, you decide the bump and make it. The policy, the judgement calls and the
history are in [server/src/CRT.Server/VERSION.md](../server/src/CRT.Server/VERSION.md); read it before bumping.

SemVer 2.0.0, judged on **the HTTP API an installed client depends on**: MAJOR when a client that
worked can now fail (a route or field renamed or removed, a field made required, a rule that starts
refusing what it accepted); MINOR for new behaviour that breaks nobody; PATCH for a defect fix or
anything no caller can observe. **A change only to `CRT.Data` still bumps the server** when the
server's behaviour moves with it. **The numbering RESTARTED at `1.0.0` on 2026-10-05** (owner request,
at go-live) **and again on 2026-10-09** (owner request, with the contribution data reset again -
nothing had been released to anybody else), the API version back at 1 with it (`api-revision-1.txt`
then holds that day's API). The earlier numberings (development up to `5.1.0`, then `1.0.0` to
`2.1.0`) are archived at the bottom of VERSION.md without backticks, so `ServerVersionTests` reads
only the live table. A server version named in an older comment ("server 4.3.0") is one of those
series; every version since the second restart holds all of it. The next breaking change is `4.0.0`.

Three edits per bump: `InformationalVersion` in [CRT.Server.csproj](../server/src/CRT.Server/CRT.Server.csproj),
a row in VERSION.md's history saying what a caller would notice and why, and a section of one-line bullets in
[RELEASE-NOTES.md](../server/src/CRT.Server/RELEASE-NOTES.md) - the release's text in CRT-Server, said as a reader of
that list meets it. `GET /api/health` reports it,
without the `+<commit>` metadata (the endpoint is public). **Machine-checked:** the `Stop` hook
[hooks/server-version-bump.sh](hooks/server-version-bump.sh) warns when a file the service is built
from changed while the version stood still - "nothing a caller can observe changed" is sometimes the
right answer.

**THE SERVER'S CHANGELOG IS YOURS TO KEEP, ALWAYS, IN THE SAME CHANGE** (owner request, 2026-11-24: "you should
create a changelog for the changes done in the server, just like I do for the application. You should always do
this yourself, so do have a rule for that, when there are server changes, so I can check what has changed in server
also"). It is [RELEASE-NOTES.md](../server/src/CRT.Server/RELEASE-NOTES.md) - one section per server version, newest first,
back to `1.0.0` - and the project owner reads it in CRT, under the "Maintainer" tab's Account > "Server version",
drawn as the "About" tab draws CHANGELOG.md: the server is BUILT with the file inside it (`ServerReleaseNotes`, an
`EmbeddedResource`) and sends it with `GET /api/review/server-status`, so the page shows the changelog of the server
actually deployed - the test instance's from main, the live one's from its release. So: **every change to what the
service does gets its bullets in the same change as its bump** - never "notes later", never a bump without them, a
section reworded only to make it truer. The bullets are CHANGELOG.md's kind: one line each, what a maintainer, a
contributor or the project owner notices, no class or file names and no reasons (the why is VERSION.md's row); a
change nobody can observe says "Nothing changed in what the server answers". A version once pushed to main is
deployed on the test instance, so a later change to it is a NEW version with a section of its own. The `Stop` hook
above warns when the version moved and its section is missing. Unlike CHANGELOG.md, which is the project owner's
alone ("Hands off CHANGELOG.md"), this file is written by Claude - never copy text from one into the other.

**Say the API version when it MOVES** (owner request, 2026-10-09: "whenever you change anything for
the API, then do comment what is the API version on SERVER and APPLICATION, so I always can track
this"; narrowed 2026-10-13: "It should only show when this changes"). End that turn's summary with
`API changed: Server changed from [N] to [M], Application changed from [N] to [M]`. An API change
that leaves the version alone (an added optional field or route) gets no line. Both are
`ClientVersionContract.ApiRevision` - ONE constant, so in the source they always move together; they
differ only between a deployed server and an installed CRT. Account > "Server version" shows it as
"API server version" and "API application version"; VERSION.md's history carries it per server
version (its **API** column). **Machine-checked:** the `Stop` hook
[hooks/api-version-report.sh](hooks/api-version-report.sh) prints that line once when the number
differs from the last commit, and nothing otherwise.

## Release process

**Every GitHub release in this repository is the desktop CRT's.** The live server installs the server build of the
newest one, the website's front page shows it as the newest desktop version, and installed CRTs update from it. So the
phone app never gets a GitHub release here - its versions go out through the App Store (`mobile/store/release.md`).

Versioning lives in [CRT.App.csproj](../desktop/src/CRT.App/CRT.App.csproj) (`AssemblyVersion`/`InformationalVersion`)
- bump `InformationalVersion` before releasing; it is the only place a release version is entered.
**A MAJOR or MINOR bump is when the NuGet packages get looked at** (owner request, 2026-10-12): the
`Stop` hook [hooks/nuget-check-on-version-bump.sh](hooks/nuget-check-on-version-bump.sh) compares
`InformationalVersion` with the last release (the highest `crt-<version>.txt` below it) and, once per
MAJOR.MINOR, stops the turn: run `dotnet list Classic-Repair-Toolbox.slnx package --outdated`, advise
the project owner package by package, and update nothing until they say which.
**A package reference that only raises what another package brings in carries `PinnedOver="<that
package>"`** (2026-10-14: EPPlus 8.7.1 asked for System.Security.Cryptography.Pkcs/.Xml 10.0.10, which
known vulnerabilities cover, and a known vulnerability stops a Release restore - so CRT.Data pinned both
at 10.0.13, until EPPlus 8.7.2 asked for 10.0.13 itself and the pins went, 2026-11-13; none is left).
**EPPlus stays though no board is Excel in 4.0**: a 3.x user's Excel drafts and own scope models are converted
at launch, and `convert-data-tree` reads the Excel trees. `PinnedPackagesTests` fails once that package requires the pinned version itself, no
longer brings it in, or is no longer referenced - then delete the line. A pin LOWER than something
else needs is NuGet's NU1605, a build error, so a stale pin can never hold a version down quietly.
Releases are made by hand from the GitHub Actions tab - run
[.github/workflows/build-and-release.yml](../.github/workflows/build-and-release.yml) with no inputs -
**never by pushing a tag** (that trigger was removed). Its first job reads `InformationalVersion` and
derives pre-release status (a `-` means pre-release); every other job uses that output. It runs the
test suite and stops if it is red, then a CodeQL scan, then builds, signs and packages (Velopack)
self-contained builds for win-x64, linux-x64, osx-x64 and osx-arm64, and publishes a GitHub Release
with [CHANGELOG.md](../CHANGELOG.md) as the body. The tag is created by that last step, so a failed run
leaves nothing to clean up. The release body is written by hand and is off-limits - see
[Hands off CHANGELOG.md](#hands-off-changelogmd).

**Windows signing is done INSIDE `vpk pack`** (`VPK_SIGN_TEMPLATE` running jsign against the YubiKey),
followed by a step that fails the release unless every `.exe`/`.dll` in the full `.nupkg`, and
`Setup.exe`, carries a valid signature. Do not go back to separate jsign steps around the pack - they
could not reach the `Squirrel.exe` and launcher stub Velopack adds inside the package. The template
must stay sequential (a YubiKey locks after three wrong PINs). Linux builds are not signed.
There is no separate maintainer application to release any more.

**macOS builds are signed AD HOC, and the job builds the `.app` itself** (2026-10-12, after a user's
scope connect failed with "No route to host" although Local Network was switched on for CRT: 3.0.0's
bundle was unsigned, its executable signed by the .NET SDK as `apphost` with no Info.plist bound, and
its Mach-O UUID the stock .NET apphost's, shared with every .NET app). The rules, all in the macOS job:

- **CRT writes the Info.plist** (with `NSLocalNetworkUsageDescription`), and "Compare Info.plist with
  Velopack's" fails when vpk's own plist has a key ours lacks. The bundle ID
  `com.Classic_Repair_Toolbox.Classic_Repair_Toolbox` is what every released CRT carries - never change
  it. **vpk is the Velopack package's version in CRT.App.csproj, in every build job** (owner request,
  2026-10-12: `determine-version` reads it and hands it on, installed with `--allow-downgrade` for the
  self-hosted Windows runner) - updating Velopack through NuGet moves vpk too, and on macOS the plist
  check may then need our Info.plist to follow. Never install vpk unversioned or pin it apart.
- **The data pack is in `Contents/Resources/Data`**, never `Contents/MacOS` (codesign signs every file
  there as code, a non-code file's signature lives in an extended attribute, and the update `.nupkg` is
  a zip that keeps none). CRT seeds from either (`BundledDataLocation`).
- **Each executable gets its own LC_UUID** (`.github/workflows/macos-macho-uuid.py`: uuid5 of bundle
  ID, version and RID), written BEFORE Velopack signs.
- **`VPK_SIGN_APP_IDENTITY: "-"`** makes Velopack sign the bundle (deep, hardened runtime) with
  `Assets/macOS/CRT.entitlements` - Microsoft's .NET set. Do not drop it: without an identity Velopack
  signs nothing. Keep that file a bare plist (no comments - the kernel parses it).
- **`macos-verify-bundle.sh` checks the installer's app AND the update's**, and starts the installed one
  with a Velopack fast-exit hook. Its deep check is required for the installer and only reported for the
  update: the 224 .NET assemblies still sit in `Contents/MacOS` and lose their extended-attribute
  signatures in the zip. Whether macOS's Local Network check minds that is NOT known; a single-file
  publish for macOS would remove them.
- Ad hoc is not Developer ID: Gatekeeper still asks on first open, and each release is a new program
  to macOS, so it asks about the local network again after an update. Developer ID signing and
  notarisation need the paid Apple Developer Program - the project owner's decision, not taken.
