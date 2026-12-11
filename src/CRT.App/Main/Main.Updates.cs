using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.OnlineHandling;
using Handlers.Theming;
using System;
using System.Linq;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // Application and data updates: the GitHub release-update banner (check, install, dismiss),
    // the online data-sync flow (manual and background) and its own banner, and the release-notes
    // link. See Main.axaml.cs for the file map of the whole partial class.
    // ###########################################################################################
    public partial class Main
    {
        // ###########################################################################################
        // Checks for an available update and refreshes the application update banner immediately.
        // This does not interfere with the separate main-Excel compatibility warning banner.
        // ###########################################################################################
        internal async Task CheckForAppUpdateNowAsync()
        {
            bool? available = await UpdateService.CheckForUpdateAsync();

            // A covered Drafts or Maintainer tab offers to install what was found (Main.UpdateRequired.cs).
            this.ApplyAppUpdateRequired();

            if (available == true)
            {
                this.ShowApplicationUpdateAvailableBanner();
                return;
            }

            this.HideApplicationUpdateBanner();
        }

        // ###########################################################################################
        // *** ONE BANNER, TWO REASONS A NEWER CRT IS NEEDED (code review, 2026-10-04). *** Newer main
        // Excel data that this version cannot read, and the server's "update CRT" answer to the
        // submission status check. Each is kept on its own, and the banner says every one that is
        // set - it used to say only the last one shown, so either reason overwrote the other, and
        // the server's words (shown once a run) could be lost for the rest of it. Dismissing the
        // banner forgets both: a reason shown again after that (the main Excel one, after the next
        // sync) comes back alone.
        // ###########################################################################################
        private const string MainExcelRequiresAppUpdateText =
            "Newer main data file is available, but requires a newer application version, due to breaking changes - please update the application. No more data updates will be given for this application version, and worst-case is that future data update will break UI or functionality. Consider yourself informed 😁";

        private string? thisMainExcelUpdateReason;
        private string? thisSubmissionsUpdateReason;

        // ###########################################################################################
        // Shows the dedicated dismissable warning banner explaining that newer main Excel data
        // exists but requires a newer application version before it can be used.
        // ###########################################################################################
        private void ShowMainExcelRequiresAppUpdateBanner()
        {
            this.thisMainExcelUpdateReason = Main.MainExcelRequiresAppUpdateText;
            this.ShowRequiresAppUpdateBanner();
        }

        // The main Excel reason, as the startup and the sync raise it - for tests.
        internal void ShowMainExcelRequiresAppUpdateBannerForTests() => this.ShowMainExcelRequiresAppUpdateBanner();

        // ###########################################################################################
        // The same dismissable banner for the server's "update CRT" answer to the submission status
        // check (2026-10-04) - beside the main Excel reason when that is shown too.
        // ###########################################################################################
        private void ShowSubmissionsRequireAppUpdateBanner(string text)
        {
            this.thisSubmissionsUpdateReason = text;
            this.ShowRequiresAppUpdateBanner();
        }

        // Every reason that is set, one paragraph each.
        private void ShowRequiresAppUpdateBanner()
        {
            string[] reasons = new[] { this.thisMainExcelUpdateReason, this.thisSubmissionsUpdateReason }
                .Where(reason => !string.IsNullOrWhiteSpace(reason))
                .Select(reason => reason!)
                .ToArray();

            NoticeEmphasis.Show(this.MainExcelRequiresAppUpdateBannerText, string.Join(Environment.NewLine + Environment.NewLine, reasons));
            this.MainExcelRequiresAppUpdateBannerDismissButton.IsEnabled = true;
            this.MainExcelRequiresAppUpdateBanner.IsVisible = reasons.Length > 0;
        }

        // The banner's words while it is shown, or null - for tests.
        internal string? RequiresAppUpdateBannerTextForTests =>
            this.MainExcelRequiresAppUpdateBanner.IsVisible ? NoticeEmphasis.TextOf(this.MainExcelRequiresAppUpdateBannerText) : null;

        // ###########################################################################################
        // Hides the dedicated main-Excel compatibility warning banner and clears its persisted
        // visible state for the current session.
        // ###########################################################################################
        private void HideMainExcelRequiresAppUpdateBanner()
        {
            this.MainExcelRequiresAppUpdateBanner.IsVisible = false;
            this.thisMainExcelUpdateReason = null;
            this.thisSubmissionsUpdateReason = null;
        }

        // ###########################################################################################
        // Shows the normal application update banner when GitHub reports that a newer installed
        // application package is available for download.
        // ###########################################################################################
        private void ShowApplicationUpdateAvailableBanner()
        {
            // The "(simulated)" suffix is the only thing distinguishing a faked update from a real
            // one on screen, and screenshots are what arrive in bug reports.
            string simulatedSuffix = SimulationOptions.Current.SimulateUpdate ? " (simulated)" : string.Empty;
            NoticeEmphasis.Show(this.UpdateBannerText, $"Version [{UpdateService.PendingVersion}] is available{simulatedSuffix}");
            this.UpdateBannerInstallButton.IsVisible = true;
            this.UpdateBannerViewNotesButton.IsVisible = true;
            this.UpdateBannerInstallButton.IsEnabled = true;
            this.UpdateBannerViewNotesButton.IsEnabled = true;
            this.UpdateBannerDismissButton.IsEnabled = true;
            this.UpdateBanner.IsVisible = true;
        }

        // ###########################################################################################
        // Hides the normal application update banner without affecting the separate main-Excel
        // compatibility warning banner.
        // ###########################################################################################
        private void HideApplicationUpdateBanner()
        {
            this.UpdateBanner.IsVisible = false;
        }

        // ###########################################################################################
        // Dismisses the dedicated main-Excel compatibility warning banner.
        // ###########################################################################################
        private void OnMainExcelRequiresAppUpdateBannerDismiss(object? sender, RoutedEventArgs e)
        {
            this.HideMainExcelRequiresAppUpdateBanner();
        }

        // ###########################################################################################
        // Dismisses the normal application update banner without cancelling the update.
        // ###########################################################################################
        private void OnUpdateBannerDismiss(object? sender, RoutedEventArgs e)
        {
            this.HideApplicationUpdateBanner();
        }

        // ###########################################################################################
        // Performs the manual UI data update check as a single visible sync flow.
        // Startup sync behavior remains unchanged and is handled separately during application launch.
        //
        // Its own card says what it is doing and then what it found (owner report, 2026-10-11 - see
        // the data-check notice in Main.DataSyncStatus.cs). Somebody asked for this check, from the
        // icon or the Configuration tab, so a check that could not finish stays on screen until closed.
        // ###########################################################################################
        internal async Task CheckForDataUpdatesNowAsync()
        {
            // The boards a card says have no data here come with this check (Main.DataNeededNotice.cs).
            this.HideDataNeededNotice();
            this.BeginDataSyncProgress();
            this.StartDataSyncStatusIconSpin();

            try
            {
                var syncResult = await DataManager.CheckForDataUpdatesNowAsync(
                    status => Dispatcher.UIThread.Post(() => this.ReportDataSyncStatus(status)),
                    filePath => Dispatcher.UIThread.Post(() => this.ReportDataSyncFile(filePath)));

                this.FinishDataCheck(syncResult.ChangedCount, atLaunch: false);

                if (syncResult.ChangedCount < 0)
                {
                    return;
                }

                // The files a published board names may have arrived since it was checked (TabDrafts.Problems.cs).
                if (syncResult.ChangedCount > 0)
                {
                    this.TabDrafts.CheckPublishedBoardAgain();
                }

                if (syncResult.MainExcelChanged)
                {
                    this.RefreshHardwareAndBoardSelectionsAfterMainExcelSync();
                }

                if (DataManager.DataUpdateRequiresAppUpdate)
                {
                    this.ShowMainExcelRequiresAppUpdateBanner();
                }

                if (UserSettings.AllowDeletionOfOrphanAndNonUsedFiles)
                {
                    _ = DataManager.DeleteOrphanAndUnusedFilesAsync();
                }

                // ###########################################################################################
                // *** A SYNC RETIRES PUBLISHED DRAFTS TOO (owner report, 2026-10-01). *** The project
                // owner synced after their submission reached production and expected the draft to
                // go; it stayed until the periodic submission check happened to run.
                //
                // Retirement used to hang off the status check alone (Main.axaml.cs' launch check and
                // Main.SubmissionChecks.cs' periodic one), which a sync never performs. But a sync is
                // precisely WHEN a draft becomes retirable: DraftRetirement refuses to retire a draft
                // until the published board is on this machine and equals it, and the sync is what
                // brings those bytes down. So the receipt could have said "published" for days while
                // the local board was still the old one, and only this sync made the two agree.
                //
                // The receipts are not re-asked here - that is the status check's job and it has its
                // own interval. This only re-tests the drafts against the data that just arrived,
                // which is cheap when nothing qualifies (FindAsync returns nothing and the method
                // falls through to its refresh).
                // ###########################################################################################
                await this.RetirePublishedDraftsAsync();
            }
            finally
            {
                // A check that threw never said what it found - without this its card would read
                // "please wait" for ever.
                if (this.thisIsDataCheckOnCard)
                {
                    this.FinishDataCheck(-1, atLaunch: false);
                }

                this._currentSyncFileRelativePath = string.Empty;
                this.StopDataSyncStatusIconSpin();
            }
        }

        // ###########################################################################################
        // THE SCOPE MODELS LISTED AGAIN (DataManager.ScopeModelsListed - a manual data check reads the
        // main file again on the pool): an own model may have been taken over or renamed by one
        // published since, and the Oscilloscope tab follows AT ONCE, not after the whole check (code
        // review, 2026-10-29: in between, a change typed into the renamed model was dropped). Called
        // once from StartAsync; the static event reaches no test.
        // ###########################################################################################
        private void StartFollowingScopeModels() =>
            DataManager.ScopeModelsListed += () => Dispatcher.UIThread.Post(this.TabOscilloscopeControl.FollowScopeModelsReloaded);

        // ###########################################################################################
        // Syncs any remaining non-Excel files and returns the number of files that changed.
        // ###########################################################################################
        private async Task<int> SyncRemainingFilesAsync()
        {
            if (!DataManager.HasPendingSync)
            {
                return 0;
            }

            return await DataManager.SyncRemainingAsync(
                status => Dispatcher.UIThread.Post(() => this.ReportDataSyncStatus(status)),
                filePath => Dispatcher.UIThread.Post(() => this.ReportDataSyncFile(filePath)));
        }

        // The launch sync, for tests - with no manifest fetched, it touches no network.
        internal Task StartBackgroundSyncForTests() => this.StartBackgroundSyncAsync();

        // ###########################################################################################
        // Starts the remaining background sync without blocking the caller.
        //
        // Returns a Task rather than being async void so StartAsync can compose it. It still swallows
        // its own exceptions in the catch below, so nothing faults out of here either way - the
        // signature change is about being awaitable, not about changing failure behaviour.
        //
        // *** IT SAYS WHAT IT DID, ON ITS OWN CARD (owner report, 2026-10-11). *** The splash screen
        // fetched the manifest and the Excel files; this compares the rest. The data-check card
        // shows it running and then what it found (Main.DataSyncStatus.cs) - including a launch
        // whose manifest could not be fetched, which used to pass in silence. It never touches the
        // card the draft drift uses: that is raised by the first board load just before this runs,
        // and the old shared card hid it again here, so a draft's board having moved was never said
        // at launch.
        // ###########################################################################################
        private async Task StartBackgroundSyncAsync()
        {
            // ###########################################################################################
            // *** ONLY WHAT THIS CHECK STARTED IS ENDED HERE (code review, 2026-10-11). *** The early
            // returns below start nothing, and the finally still stopped the spinner and finished
            // whatever check was on the card - another check's, had one been running: its spinner
            // count went one short (the icon clickable again mid-check, so a second check could start
            // beside it) and its card said it could not check.
            // ###########################################################################################
            bool started = false;

            try
            {
                if (!UserSettings.CheckDataOnLaunch)
                {
                    return;
                }

                // Launch sync is on, yet nothing to sync: the splash screen could not fetch the
                // manifest (offline, or the server did not answer). A check already running says
                // what it found itself - its card is not this one's to finish.
                if (!DataManager.HasPendingSync)
                {
                    if (!this.thisIsDataCheckOnCard)
                    {
                        this.FinishDataCheck(-1, atLaunch: true);
                    }

                    return;
                }

                // The splash's half of this check - the main file and the board files - counts too.
                this.BeginDataSyncProgress(failedAlready: DataManager.FailedDownloadsAtLaunch);
                this.StartDataSyncStatusIconSpin();
                started = true;

                int changed = await this.SyncRemainingFilesAsync();

                this.FinishDataCheck(changed, atLaunch: true);

                // The files a published board names may have arrived since it was checked (TabDrafts.Problems.cs).
                if (changed > 0)
                {
                    this.TabDrafts.CheckPublishedBoardAgain();
                }

                // No orphan clean-up here (2026-11-16, performance walkthrough): the one scheduled as
                // the window opens (ScheduleOrphanAndUnusedFileCleanupIfEnabled) waits for this very
                // sync and runs on the same settings - started here too, every launch walked the whole
                // data tree twice.
            }
            catch (Exception ex)
            {
                Logger.Warning($"Background data sync failed - [{ex.Message}]");
            }
            finally
            {
                if (started)
                {
                    // A sync that threw never said what it found - see CheckForDataUpdatesNowAsync.
                    if (this.thisIsDataCheckOnCard)
                    {
                        this.FinishDataCheck(-1, atLaunch: true);
                    }

                    this.StopDataSyncStatusIconSpin();
                }

                this.thisBackgroundStartupSyncCompletionSource.TrySetResult(true);
            }
        }

        // ###########################################################################################
        // Manually reloads the current board configuration.
        // ###########################################################################################
        private void OnRefreshBoardClick(object? sender, RoutedEventArgs e)
        {
            this.DataCheckBanner.IsVisible = false;
            this.ReloadCurrentBoardFromDisk(string.Empty);
        }

        // ###########################################################################################
        // Dismisses the sync banner.
        // ###########################################################################################
        private void OnSyncBannerDismiss(object? sender, RoutedEventArgs e)
        {
            this._isShowingDataSyncDisabledBanner = false;
            this.SyncBanner.IsVisible = false;
        }

        // ###########################################################################################
        // Dismisses the sync banner when clicking anywhere on it.
        // ###########################################################################################
        private void OnSyncBannerPointerPressed(object? sender, PointerPressedEventArgs e)
        {
            this._isShowingDataSyncDisabledBanner = false;
            this.SyncBanner.IsVisible = false;
        }

        // ###########################################################################################
        // Opens the GitHub release notes page for the pending update version.
        // ###########################################################################################
        private void OnViewReleaseNotesClick(object? sender, RoutedEventArgs e)
        {
            string version = UpdateService.PendingVersion ?? string.Empty;
            string url = string.IsNullOrWhiteSpace(version)
                ? AppConfig.GitHubReleasesUrl
                : AppConfig.GitHubReleaseUrl(version);
            OpenUrl(url);
        }

        // ###########################################################################################
        // Downloads and installs the pending update, showing progress in the banner text.
        //
        // A SUCCESSFUL install never returns: ApplyUpdatesAndRestart replaces the process. So every
        // path that reaches the code after the await is a FAILURE, and the banner has to be handed
        // back to the user - it was left reading "Downloading update..." with all three buttons
        // disabled, which is a dead end: no way to retry, no way to dismiss it, and no indication
        // that anything went wrong. DownloadAndInstallAsync catches its own exceptions and reports
        // failure by returning false (the detail is in the log), so the false branch is not an
        // unusual case to be ignored - it is the only way a failure can present at all.
        //
        // The try is there for the same reason TabWorkbooks.OpenEntryEditor carries one: this is an
        // "async void" handler, so anything thrown here - including by the button property writes
        // before the await - is rethrown on the sync context with no caller to catch it and reaches
        // App's global handler as a process-fatal crash. Losing the whole application over a failed
        // update check would be a far worse outcome than the update not installing.
        //
        // *** ALSO THE "CRT HAS TO BE UPDATED" OVERLAY'S BUTTON (2026-10-09; Main.UpdateRequired.cs). ***
        // The banner is where the download's progress and a failure are said, so it is shown for an
        // install started there too - even one the user had dismissed.
        //
        // *** UNSAVED TABLE EDITS ARE ASKED ABOUT FIRST (code review, 2026-10-09). *** The restart
        // exits the process without the window's Closing event, so quitting's question was never
        // asked and the edits were gone - from the overlay's button above all, over a Drafts tab it
        // had made unreachable, saying "nothing is lost". Cancel installs nothing.
        // ###########################################################################################
        private async void OnInstallUpdateClick(object? sender, RoutedEventArgs e) =>
            await this.InstallPendingUpdateAsync();

        // Downloads and installs without GitHub or a restart - for tests: true as if installed. It is handed
        // what the real install runs once the download is in, right before the restart.
        internal Func<Func<Task>, Task<bool>>? DownloadAndInstallOverrideForTests { get; set; }

        // Run between the drafts saved for an install and "Capture from oscilloscope pin-by-pin" closed - for a test, a capture taken there.
        internal Func<Task>? AfterLeavingConfirmedForTests { get; set; }

        // An update being downloaded and installed: "Capture new baseline" on a component info window - a window of its own, which the wait
        // does not cover - opens nothing meanwhile, as the restart would throw what it captured away unasked (a fourth code review,
        // 2026-12-11; CaptureBaselineAsync).
        private bool thisInstallingUpdate;

        // ###########################################################################################
        // Once the download is in, right before the restart: what quitting lets go of on its way out (code
        // review, 2026-11-01). The restart exits without a Closing event, so a draft only looked at came
        // back after the update as a draft of the contributor's - and a round of deep captures left the
        // oscilloscope's memory deep (2026-12-06; PutOscilloscopeBackAsync). Not earlier: a download that
        // fails leaves CRT running on them. Nothing here may stop the update, so a failure is only logged.
        // ###########################################################################################
        private Task BeforeUpdateRestartAsync()
        {
            Func<Task> beforeRestart = async () =>
            {
                try
                {
                    this.TabDrafts.LetGoOfUntouchedDraftBeforeRestart();
                }
                catch (Exception ex)
                {
                    Logger.Warning($"A draft only looked at could not be let go of before the restart - [{ex.Message}]");
                }

                // A collection's window keeps a box when it is left or the window closes, and the restart does neither.
                try
                {
                    this.SaveOpenCollectionEdits();
                }
                catch (Exception ex)
                {
                    Logger.Warning($"A collection's window could not keep what was typed in it before the restart - [{ex.Message}]");
                }

                try
                {
                    await this.PutOscilloscopeBackAsync();
                }
                catch (Exception ex)
                {
                    Logger.Warning($"The oscilloscope could not be put back before the restart - [{ex.Message}]");
                }
            };

            return Dispatcher.UIThread.InvokeAsync(beforeRestart);
        }

        internal async Task InstallPendingUpdateAsync()
        {
            try
            {
                if (!await this.ConfirmLeavingTablesAsync())
                    return;

                if (this.AfterLeavingConfirmedForTests is { } afterConfirmed)
                {
                    await afterConfirmed();
                }

                // A capture that came while the drafts were saved - a round goes on in that window, which the save's wait does not cover -
                // asked about as those before it were, and nothing installed (a third code review, 2026-12-11: thrown away unasked).
                if (this.TabDrafts.KeepsWaitingCaptures())
                    return;

                // "Capture from oscilloscope pin-by-pin" closed now - nothing waits in it, as was just asked - so that nothing is captured
                // under the download: the restart would throw it away unasked, the window's keys being outside the wait (code review,
                // 2026-12-11). A download that fails leaves it closed; it is opened again from the pane.
                this.TabDrafts.CloseBaselineCaptureWindow();
                this.thisInstallingUpdate = true;

                this.UpdateBanner.IsVisible = true;
                this.UpdateBannerInstallButton.IsEnabled = false;
                this.UpdateBannerViewNotesButton.IsEnabled = false;
                this.UpdateBannerDismissButton.IsEnabled = false;
                NoticeEmphasis.Show(this.UpdateBannerText, "Downloading update...");

                // ###########################################################################################
                // *** UNDER THE "PLEASE WAIT" OVERLAY (2026-09-28). *** The application restarts at the
                // end, so nothing should be started meanwhile. Each percentage starts the two minutes
                // again - a large download on a slow line is never cut off while it is moving - and a
                // download that stops moving for two minutes is CANCELLED, not left to restart the
                // application later under somebody who has carried on working.
                // ###########################################################################################
                WaitResult<bool> waited = await BusyOverlay.RunAsync(this, CrtWaitWording.DownloadingUpdate, context =>
                    this.DownloadAndInstallOverrideForTests?.Invoke(this.BeforeUpdateRestartAsync) ?? UpdateService.DownloadAndInstallAsync(
                        progress =>
                        {
                            context.Report(CrtWaitWording.DownloadingUpdateAt(progress), progress / 100.0);
                            Dispatcher.UIThread.Post(() => NoticeEmphasis.Show(this.UpdateBannerText, $"Downloading update: {progress}%"));
                        },
                        context.Token,
                        this.BeforeUpdateRestartAsync));

                if (waited.IsTimedOut)
                {
                    this.RestoreUpdateBannerAfterFailedInstall();
                    NoticeEmphasis.Show(this.UpdateBannerText, CrtWaitWording.UpdateNoProgress);
                    return;
                }

                bool installed = waited.Value;

                if (!installed)
                {
                    this.RestoreUpdateBannerAfterFailedInstall();
                }
            }
            catch (Exception ex)
            {
                Logger.Critical($"Installing the update failed unexpectedly: [{ex.Message}]", alreadyShown: true);
                this.RestoreUpdateBannerAfterFailedInstall();
            }
            finally
            {
                this.thisInstallingUpdate = false;
            }
        }

        // ###########################################################################################
        // Puts the update banner back into an actionable state after a failed install, so the user
        // can retry or dismiss it. Says the install failed and points at the log, since the reason
        // itself was written there by whatever gave up (UpdateService logs the exception).
        // ###########################################################################################
        private void RestoreUpdateBannerAfterFailedInstall()
        {
            NoticeEmphasis.Show(this.UpdateBannerText, "The update could not be installed - see the log for details.");

            this.UpdateBannerInstallButton.IsEnabled = true;
            this.UpdateBannerViewNotesButton.IsEnabled = true;
            this.UpdateBannerDismissButton.IsEnabled = true;
        }

        // Lets a headless test drive the failed-install recovery without a real update to fail.
        // The click handler itself cannot be exercised: UpdateService.DownloadAndInstallAsync reaches
        // GitHub over the network, which no test may do.
        internal void RestoreUpdateBannerAfterFailedInstallForTests() =>
            this.RestoreUpdateBannerAfterFailedInstall();
    }
}
