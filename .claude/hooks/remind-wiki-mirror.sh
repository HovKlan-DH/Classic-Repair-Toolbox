#!/usr/bin/env bash
#
# Stop hook - points out when code changed that a mirrored Wiki page documents.
#
# Assets/Wiki/ is the source of truth for the GitHub Wiki, which the maintainer
# updates by hand. CLAUDE.md says documentation ships in the same commit as the
# code it describes, but that is an instruction the agent has to remember, and
# a page that silently goes stale is not discovered until someone reads it and
# is misled. This makes the reminder mechanical instead.
#
# It WARNS, never blocks. A wrong or unnecessary warning must not trap a
# session, and unlike a red test suite there is no objective pass/fail here -
# whether a change is user-visible is a judgement call. The agent gets the
# list and decides.
#
# It is also deliberately CONSERVATIVE about staying quiet: it fires only on
# paths that map to a page, and it goes silent once the mapped page has been
# touched in the same working state. Better to miss an edge case than to cry
# wolf every turn until the noise gets the hook deleted.
#
# Turn it off with /hooks, or by deleting its block from .claude/settings.json.

set -uo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/../.." && pwd)" || exit 0
cd "$ROOT" || exit 0

WIKI="Assets/Wiki"
STAMP=".claude/.wiki-reminded"

[ -d "$WIKI" ] || exit 0

# Every changed file since HEAD, committed-but-unpushed included: a page must be
# updated in the same CHANGE as the code, not merely before the next push.
#
# The hooks' own dot-stamps under .claude/ are filtered out: they are untracked,
# so writing one would otherwise change the very fingerprint used to decide
# whether this state has already been reported, and the reminder would repeat
# on every single turn.
UPSTREAM="$(git rev-parse --abbrev-ref --symbolic-full-name '@{u}' 2>/dev/null || echo '')"
BASE="HEAD"
if [ -n "$UPSTREAM" ] && git merge-base --is-ancestor "$UPSTREAM" HEAD 2>/dev/null; then
    BASE="$UPSTREAM"
fi

CHANGED="$(
    {
        git diff --name-only "$BASE" 2>/dev/null
        git diff --name-only 2>/dev/null
        git diff --name-only --cached 2>/dev/null
        git ls-files --others --exclude-standard 2>/dev/null
    } | sort -u | grep -v '^\.claude/\.' 
)"

[ -n "$CHANGED" ] || exit 0

# code-path regex -> the Wiki pages that document it.
# Kept deliberately short: only pages whose content is decided by that code.
MAP="
desktop/src/CRT.App/Tabs/Workbooks/|desktop/src/CRT.App/Tabs/Worklog/|desktop/src/CRT.App/Handlers/Data/Worklog|desktop/src/CRT.App/Handlers/Data/Workbook=Workbooks-tab Workbooks-Daily-use Workbooks-Browsing-and-search Workbooks-Export-and-data Workbooks-Getting-started Workbooks-Devices
desktop/src/CRT.App/Handlers/Data/OwnedDevice|desktop/src/CRT.App/Main/Main\.Devices|desktop/src/CRT.App/Tabs/Worklog/OwnedDevice|desktop/src/CRT.App/Tabs/Worklog/CreateWorkbook=Workbooks-Devices Workbooks-Daily-use
desktop/src/CRT.App/Main/Main\.Worklog|desktop/src/CRT.App/Main/BarPicker=Workbooks-Daily-use
desktop/src/CRT.App/Controls/RichNote/|desktop/src/CRT.App/Handlers/Data/RichNoteEditing|shared/src/CRT.Data/RichNote=Workbooks-Daily-use Board-JSON
desktop/src/CRT.App/Main/Main\.DeviceList=Workbooks-Devices
desktop/src/CRT.App/Handlers/Data/SimulationOptions|desktop/src/CRT.App/Handlers/Data/DataManager|desktop/src/CRT.App/Handlers/Data/DraftManager=Commandline-parameters Explanation-of-data-files
shared/src/CRT.Data/BoardDocument|shared/src/CRT.Data/DataTreeLayout|shared/src/CRT.Data/DataTreeJson=Board-JSON Explanation-of-data-files
shared/src/CRT.Data/RecordingScreen|desktop/src/CRT.App/Tabs/Drafts/TabDrafts\.RecordingScreens=Board-JSON Explanation-of-data-files Controlling-oscilloscope-with-keyboard
shared/src/CRT.Data/MasterListing|shared/src/CRT.Data/MainFileListing|shared/src/CRT.Data/MainDocument=Explanation-of-data-files
desktop/src/CRT.App/Handlers/MiniPro/=MiniPro-programmer
desktop/src/CRT.App/Handlers/Oscilloscope/|desktop/src/CRT.App/Tabs/Oscilloscope/=Synchronize-oscilloscope Controlling-oscilloscope-with-keyboard
desktop/src/CRT.App/Handlers/Oscilloscope/ScopeModelFields|desktop/src/CRT.App/Handlers/Oscilloscope/ScopeCommand|desktop/src/CRT.App/Handlers/Oscilloscope/ScopeTriggerTypes|desktop/src/CRT.App/Handlers/Oscilloscope/DeepValueTrial|desktop/src/CRT.App/Handlers/Oscilloscope/ScopeModelAiRequest|desktop/src/CRT.App/Handlers/Oscilloscope/DeepCaptureTest|desktop/src/CRT.App/Tabs/Oscilloscope/TabOscilloscope\.Model|desktop/src/CRT.App/Tabs/Oscilloscope/TabOscilloscope\.TestResults|desktop/src/CRT.App/Tabs/Oscilloscope/TabOscilloscope\.DeepCaptureTest=Oscilloscope-model
shared/src/CRT.Data/OscilloscopeModel|shared/src/CRT.Data/OwnOscilloscope|server/src/CRT.Server/Handlers/Submissions/OscilloscopeModel|server/src/CRT.Server/Handlers/Submissions/AdminEndpoints\.Oscilloscope=Synchronize-oscilloscope Maintainer-tab Information-collected
desktop/src/CRT.App/Handlers/Oscilloscope/ScopeConnectionHint|\.github/workflows/build-and-release\.yml|\.github/workflows/macos-=Compiling-yourself-from-source
shared/src/CRT.Data/KiCadRawProjectLoader|shared/src/CRT.Data/KiCadProjectData|shared/src/CRT.Data/KiCadSheetReferences|desktop/src/CRT.App/Handlers/Data/KiCadImportSummary|desktop/src/CRT.App/Tabs/Drafts/KiCadDataPanel|desktop/src/CRT.App/Handlers/Geometry/TraceColours=KiCad-folder
shared/src/CRT.Data/BoardTable|shared/src/CRT.Data/BoardDataDiffer|shared/src/CRT.Data/BoardRowOrder|desktop/src/CRT.App/Handlers/Maintainer/ReviewNotInTable|desktop/src/CRT.App/Controls/BoardTable/=Maintainer-tab Table-view
shared/src/CRT.Data/DraftRetirement|desktop/src/CRT.App/Handlers/Data/PublishedDraftRetirer=Explanation-of-data-files
shared/src/CRT.Data/SubmissionReceipt|desktop/src/CRT.App/Tabs/Drafts/SubmitDraftWindow=Information-collected
shared/src/CRT.Data/DraftFileResolver|shared/src/CRT.Data/DraftBoardSource=View-boards-from-online-source
desktop/src/CRT.App/Main/Main\.DataSyncStatus|desktop/src/CRT.App/Handlers/Data/DataSyncStatusTip|desktop/src/CRT.App/Handlers/Data/DataCheckNotice=Explanation-of-data-files
desktop/src/CRT.App/Main/Main\.NoticeDemo=Commandline-parameters
desktop/src/CRT.App/Main/Main\.Tours|desktop/src/CRT.App/Handlers/Tours/|desktop/src/CRT.App/Main/TourOverlay=Getting-started Commandline-parameters
desktop/src/CRT.App/CRT\.App\.csproj|Classic-Repair-Toolbox\.slnx=Compiling-yourself-from-source Development-tools-used
desktop/src/CRT.App/Handlers/Online/BoardView|desktop/src/CRT.App/Main/Main\.BoardViews|shared/src/CRT.Data/BoardViewContract|shared/src/CRT.Data/CheckInContract|server/src/CRT.Server/Handlers/Usage/ApiUsage|server/src/CRT.Server/Handlers/Usage/CheckIn|server/src/CRT.Server/Handlers/Usage/CountryLookup|server/src/CRT.Server/Handlers/Usage/MySqlCountryTable|desktop/src/CRT.App/Handlers/Online/OnlineServices\.CheckIn=Information-collected
desktop/src/CRT.App/Tabs/Maintainer/|desktop/src/CRT.App/Main/Main\.Maintainer|desktop/src/CRT.App/Handlers/Maintainer/|desktop/src/CRT.App/Main/Account/|desktop/src/CRT.App/Main/Main\.Account|shared/src/CRT.Data/DisplayNames|shared/src/CRT.Data/AccountWording=Maintainer-tab
desktop/src/CRT.App/Tabs/Feedback/|desktop/src/CRT.App/Handlers/Data/FeedbackWording|shared/src/CRT.Data/FeedbackComposition|shared/src/CRT.Data/FeedbackContract|server/src/CRT.Server/Handlers/Feedback/=Information-collected
desktop/src/CRT.App/Handlers/Collections/|desktop/src/CRT.App/Main/Collections/|desktop/src/CRT.App/Main/Main\.Collections|shared/src/CRT.Data/Collection|server/src/CRT.Server/Handlers/Collections/|server/src/CRT.Server/Handlers/Accounts/WebSessions=Information-collected
desktop/src/CRT.App/Main/Main\.UpdateRequired|desktop/src/CRT.App/Controls/UpdateRequiredOverlay|desktop/src/CRT.App/Handlers/Online/AppUpdateRequire=Maintainer-tab
"

HITS=""
while IFS='=' read -r pattern pages; do
    [ -n "${pattern:-}" ] || continue
    printf '%s\n' "$CHANGED" | grep -qE "^($pattern)" || continue
    for page in $pages; do
        # Already updated in this same change? Then it is not stale - stay quiet.
        printf '%s\n' "$CHANGED" | grep -qx "$WIKI/$page.md" && continue
        [ -f "$WIKI/$page.md" ] || continue
        case " $HITS " in *" $page "*) ;; *) HITS="$HITS $page" ;; esac
    done
done <<< "$MAP"

HITS="$(printf '%s' "$HITS" | tr ' ' '\n' | grep -v '^$' | sort -u)"
[ -n "$HITS" ] || exit 0

# Do not repeat the same reminder for the same working state - one nudge per
# distinct change, not one per turn.
CURRENT="$(printf '%s\n%s' "$CHANGED" "$HITS" | sha256sum | cut -d' ' -f1)"
if [ -f "$STAMP" ] && [ "$(cat "$STAMP" 2>/dev/null)" = "$CURRENT" ]; then
    exit 0
fi
printf '%s' "$CURRENT" > "$STAMP"

LIST="$(printf '%s' "$HITS" | tr '\n' ',' | sed 's/,$//; s/,/, /g')"

printf '{"systemMessage":"Wiki mirror: code changed that these pages document - %s. If the change is user-visible, update the page(s) in Assets/Wiki/ now (same change as the code, per CLAUDE.md) and tell the maintainer which ones need re-pasting into the Wiki. If nothing user-facing changed, ignore this."}\n' "$LIST"
exit 0
