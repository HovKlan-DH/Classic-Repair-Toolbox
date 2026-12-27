# ###########################################################################################
# THE FLAKE HUNT (2026-11-30): finds the tests that pass on this machine and fail on CI.
#
# CI runs the test projects at once (these five, and the phone app's since 2026-12-27) on a 4-vCPU Linux runner, with coverage - far slower than a
# developer's machine - so a test that looks at a passing moment instead of waiting for an outcome (a save
# still in flight, a timer that fired early, a draft still being read) fails there now and then, and only
# there. This runs the five built test executables at once, as CI runs them, pinned to a few cores, round
# after round, and lists every test that failed in any round. The first two rounds on two cores found the
# "UI" / "Table" switch showing "Board status" while the table opened - a test failing one time in two, and
# a jump a person on a slow machine saw too.
#
#   powershell -ExecutionPolicy Bypass -File tools\flake-hunt.ps1                 one round on two cores
#   powershell -ExecutionPolicy Bypass -File tools\flake-hunt.ps1 -Rounds 4 -Mask 0xF
#
# Build first (dotnet build Classic-Repair-Toolbox.slnx -c Release) and build nothing while it runs: the
# executables are run where they were built. A round on two cores takes eight to ten minutes (2026-12-11).
# A test it names is fixed to wait for what it means (CLAUDE.md, "Headless UI tests"), never given a
# longer pause. One round, once a task, at its end (owner request, 2026-12-11) - two rounds after every
# set of fixes cost some 50 minutes that day.
#
# A TEST THAT HANGS IS NAMED, AND THE ROUND ENDS (2026-12-06: CI stood still for 20 minutes in the
# Contribute UI tests, and its log named nothing - VSTest prints a test only once it has finished): each
# runner reports a test still running after a minute ("Long Running Test", in its log), and a process
# still running after -MinutesPerRound is ended, every test it reported as long running listed.
# ###########################################################################################

param(
    [int]$Rounds = 1,

    # Which logical processors the five share: 0x3 is two (harsher than CI), 0xF four.
    [long]$Mask = 0x3,

    # A round still running after this long has a test that hangs.
    [int]$MinutesPerRound = 20,

    [string]$Out = (Join-Path $env:TEMP 'CRT-flake-hunt')
)

$root = Split-Path -Parent $PSScriptRoot
$projects = 'CRT.App.Tests', 'CRT.App.UiTests', 'CRT.App.ContributeUiTests', 'CRT.Data.Tests', 'CRT.Server.Tests'

# The folder each project's tests are in: the desktop application's, the shared library's or the server's.
$folders = @{ 'CRT.Data.Tests' = 'shared'; 'CRT.Server.Tests' = 'server' }

function Get-TestExe([string]$project) {
    $folder = if ($folders.ContainsKey($project)) { $folders[$project] } else { 'desktop' }
    Join-Path $root "$folder\tests\$project\bin\Release\net10.0\$project.exe"
}

foreach ($project in $projects) {
    $exe = Get-TestExe $project

    if (-not (Test-Path $exe)) {
        Write-Error "Not built: $exe - run dotnet build Classic-Repair-Toolbox.slnx -c Release first."
        exit 2
    }
}

New-Item -ItemType Directory -Force $Out | Out-Null
Get-ChildItem $Out -Filter 'round-*' | Remove-Item -Force

$failures = @()

for ($round = 1; $round -le $Rounds; $round++) {
    $started = Get-Date
    $running = @()

    foreach ($project in $projects) {
        $exe = Get-TestExe $project
        $process = Start-Process -FilePath $exe -ArgumentList '-longRunning', '60' -WorkingDirectory (Split-Path $exe) -NoNewWindow -PassThru `
            -RedirectStandardOutput (Join-Path $Out "round-$round-$project.log") `
            -RedirectStandardError (Join-Path $Out "round-$round-$project.err")

        try { $process.ProcessorAffinity = [IntPtr]$Mask } catch { }

        $running += $process
    }

    $running | Wait-Process -Timeout ($MinutesPerRound * 60) -ErrorAction SilentlyContinue
    $hung = @()

    for ($index = 0; $index -lt $projects.Count; $index++) {
        if (-not $running[$index].HasExited) {
            $hung += $projects[$index]
            Stop-Process -Id $running[$index].Id -Force -ErrorAction SilentlyContinue
        }
    }

    $running | Wait-Process -ErrorAction SilentlyContinue

    foreach ($project in $projects) {
        $lines = Get-Content (Join-Path $Out "round-$round-$project.log")
        $summary = ($lines | Select-String -Pattern 'Total:' | Select-Object -Last 1).Line

        if ($hung -contains $project) {
            $failures += "round $round, $project - still running after $MinutesPerRound minutes: a test hangs; reported as long running:"

            foreach ($long in $lines | Select-String -Pattern 'Long Running' -SimpleMatch) {
                $failures += "    " + $long.Line.Trim()
            }
        }
        elseif (-not $summary) {
            # A process that died says no summary at all (CLAUDE.md, "A test PROCESS that dies").
            $failures += "round $round, $project - no summary: the test process died"
        }

        foreach ($failed in $lines | Select-String -Pattern '\[FAIL\]') {
            $failures += "round $round, $project - " + $failed.Line.Trim()
        }
    }

    Write-Output ("Round {0} of {1}: {2} s, {3} failure(s) so far" -f $round, $Rounds, [int]((Get-Date) - $started).TotalSeconds, $failures.Count)
}

if ($failures.Count -eq 0) {
    Write-Output "No test failed in $Rounds round(s). The logs are in $Out."
    exit 0
}

Write-Output "Failed - each log in $Out has the message and stack:"
$failures | ForEach-Object { Write-Output "  $_" }
exit 1
