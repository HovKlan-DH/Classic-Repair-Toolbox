using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Media.Imaging;
using Avalonia.Platform.Storage;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // Oscilloscope image capture: the output-folder picker, the dump-image SCPI workflow, and
    // saving a captured image to disk, and the palettes of "Run full test suite" in turn (its
    // button and its "Test results" are TabOscilloscope.TestResults.cs's). See TabOscilloscope.axaml.cs
    // for the file map of the whole partial class.
    // ###########################################################################################
    public partial class TabOscilloscope
    {
        // ###########################################################################################
        // The suite's `palettes`, in turn: one the model may do without and has no command for passed over, the trigger types together at the
        // first of them - the trigger put back after them (TabOscilloscope.TriggerTypes.cs) - and the screen picture with its preparation.
        // Each a step of `steps` when given ("Test results"), the ones after the step it stopped at said as not tried.
        // ###########################################################################################
        private async Task RunSuitePalettesAsync(
            IScopeClient scopeClient,
            OscilloscopeEntry selectedOscilloscope,
            IEnumerable<ScopeCommandPalette> palettes,
            CancellationToken cancellationToken,
            SuiteSteps? steps = null)
        {
            this.thisLastTriggerLevelVolts = null;
            this.thisLastTimeDivSeconds = null;
            this.thisLastVoltsDivVolts = null;
            this.ForgetTriggerAnswers();
            bool triggerTypesTried = false;
            List<ScopeCommandPalette> inTurn = palettes.ToList();

            try
            {
                foreach (var palette in inTurn)
                {
                    if (ScopeTriggerTypes.Setting.Contains(ScopeCommandPaletteDefinitions.GetCommands(palette)[0]))
                    {
                        if (!triggerTypesTried)
                        {
                            triggerTypesTried = true;
                            await this.ExecuteTriggerTypesAsync(scopeClient, selectedOscilloscope, cancellationToken, steps);
                        }

                        continue;
                    }

                    if (ScopeCommandPaletteDefinitions.IsPassedOver(palette, selectedOscilloscope))
                    {
                        string why = TabOscilloscope.PassedOverWhy(palette, selectedOscilloscope);
                        this.AppendOutputLine("Debug", "---");
                        this.AppendOutputLine("Info", $"{SuiteSteps.NameOf(palette)}: {why} - passed over");
                        steps?.Skip(palette, TabOscilloscope.PassedOverStep(why));
                        continue;
                    }

                    Func<Task<PaletteOutcome>> run = palette == ScopeCommandPalette.DumpImage
                        ? () => this.ExecuteDumpImageWorkflowAsync(scopeClient, selectedOscilloscope, cancellationToken)
                        : () => this.ExecutePaletteAsync(scopeClient, selectedOscilloscope, palette, cancellationToken);

                    if (steps is null)
                    {
                        await run();
                    }
                    else
                    {
                        await steps.RunAsync(palette, run);
                    }
                }
            }
            catch
            {
                steps?.SayNotTried(inTurn);
                throw;
            }
        }

        // A step passed over, as "Test results" says it: "Passed over - this model has no command for it."
        internal static string PassedOverStep(string why) => $"Passed over - {why}.";

        // ###########################################################################################
        // Executes the image dump workflow with the same preparation and cleanup pattern as shown.
        // ###########################################################################################
        private async Task<PaletteOutcome> ExecuteDumpImageWorkflowAsync(
            IScopeClient scopeClient,
            OscilloscopeEntry selectedOscilloscope,
            CancellationToken cancellationToken)
        {
            await this.ExecutePaletteAsync(
                scopeClient,
                selectedOscilloscope,
                ScopeCommandPalette.ClearStatistics,
                cancellationToken).ConfigureAwait(false);

            this.AppendOutputLine("Info", "Statistics cleared");

            await this.ExecutePaletteAsync(
                scopeClient,
                selectedOscilloscope,
                ScopeCommandPalette.Stop,
                cancellationToken).ConfigureAwait(false);

            this.AppendOutputLine("Info", "Trigger set to STOP");

            this.AppendOutputLine("Debug", "---");
            this.AppendOutputLine("Debug", "Query dump image:");

            string dumpImageCommand = ScopeCommandResolver.GetCommandText(selectedOscilloscope, ScopeCommand.DumpImage);
            if (string.IsNullOrWhiteSpace(dumpImageCommand))
            {
                throw new InvalidOperationException("No SCPI command text is defined for DumpImage");
            }

            this.AppendOutputLine("Debug", $"SCPI >> {dumpImageCommand}");

            byte[] rawData;

            try
            {
                rawData = await scopeClient.QueryBinaryBlockAsync(dumpImageCommand, cancellationToken).ConfigureAwait(false);
            }
            catch
            {
                this.NoteSuiteCommand(ScopeCommand.DumpImage, worked: false);
                throw;
            }

            this.NoteSuiteCommand(ScopeCommand.DumpImage, worked: true);
            this.AppendOutputLine("Debug", $"SCPI << <{rawData.Length} bytes binary>");

            this.AppendHexDump("Dumping FIRST 64 bytes from raw data stream:", rawData, 64, fromStart: true);
            this.AppendHexDump("Dumping LAST 64 bytes from raw data stream:", rawData, 64, fromStart: false);

            string said;
            if (ScopePayloadParser.TryExtractBinaryPayload(rawData, out byte[] payload) &&
                ScopePayloadParser.TryReadBmpMetadata(payload, out int width, out int height, out short bitsPerPixel))
            {
                said = $"A {width} x {height} picture of the screen, {payload.Length / 1024d:0.0} KB.";
                this.AppendOutputLine(
                    "Info",
                    $"Dumped image ({width}x{height}px, {bitsPerPixel}bpp BMP, {payload.Length / 1024d:0.0} KB)");
            }
            else
            {
                said = $"{rawData.Length / 1024d:0.0} KB of a picture of the screen.";
                this.AppendOutputLine(
                    "Info",
                    $"Dumped image payload ({rawData.Length / 1024d:0.0} KB)");
            }

            await this.ExecutePaletteAsync(
                scopeClient,
                selectedOscilloscope,
                ScopeCommandPalette.Run,
                cancellationToken).ConfigureAwait(false);

            this.AppendOutputLine("Info", "Trigger set to RUN");
            return new PaletteOutcome(Taken: true, said);
        }

        // ###########################################################################################
        // Opens the Avalonia folder picker and stores the selected oscilloscope image folder.
        // ###########################################################################################
        private async void OnSelectOscilloscopeImageFolderClick(object? sender, RoutedEventArgs e)
        {
            try
            {
                TopLevel? topLevel = TopLevel.GetTopLevel(this);
                if (topLevel?.StorageProvider == null)
                {
                    this.AppendOutputLine("Warning", "Folder picker is not available");
                    return;
                }

                if (!topLevel.StorageProvider.CanPickFolder)
                {
                    this.AppendOutputLine("Warning", "This platform does not support folder picking");
                    return;
                }

                IReadOnlyList<IStorageFolder> selectedFolders =
                    await topLevel.StorageProvider.OpenFolderPickerAsync(
                        new FolderPickerOpenOptions
                        {
                            Title = "Select oscilloscope image folder",
                            AllowMultiple = false
                        });

                IStorageFolder? selectedFolder = selectedFolders.FirstOrDefault();
                string? selectedPath = selectedFolder?.TryGetLocalPath();

                if (string.IsNullOrWhiteSpace(selectedPath))
                {
                    return;
                }

                string normalizedPath = Path.GetFullPath(selectedPath);

                UserSettings.OscilloscopeImageFolder = normalizedPath;
                this.UpdateOscilloscopeImageFolderUi();

                this.AppendOutputLine("Info", $"Oscilloscope image folder set to [{normalizedPath}]");
            }
            catch (Exception ex)
            {
                this.AppendOutputLine("Warning", $"Failed to select oscilloscope image folder: {ex.Message}");
            }
        }

        // ###########################################################################################
        // Opens the configured oscilloscope image folder in the operating system file manager.
        // ###########################################################################################
        private void OnOpenOscilloscopeImageFolderClick(object? sender, RoutedEventArgs e)
        {
            string directoryPath = UserSettings.OscilloscopeImageFolder?.Trim() ?? string.Empty;
            if (string.IsNullOrWhiteSpace(directoryPath))
            {
                this.AppendOutputLine("Warning", "Select an oscilloscope image folder first");
                this.UpdateOscilloscopeImageFolderUi();
                return;
            }

            try
            {
                this.OpenDirectoryInFileExplorer(directoryPath);
            }
            catch (Exception ex)
            {
                this.AppendOutputLine("Warning", $"Failed to open oscilloscope image folder: {ex.Message}");
            }
        }

        // ###########################################################################################
        // Refreshes the folder path textbox and the enabled state of the open-folder button.
        // ###########################################################################################
        private void UpdateOscilloscopeImageFolderUi()
        {
            if (TabOscilloscope.QueuedToUiThread(this.UpdateOscilloscopeImageFolderUi))
            {
                return;
            }

            string directoryPath = UserSettings.OscilloscopeImageFolder?.Trim() ?? string.Empty;

            this.OscilloscopeImageFolderTextBox.Text = directoryPath;
            this.OpenOscilloscopeImageFolderButton.IsEnabled = !string.IsNullOrWhiteSpace(directoryPath);
        }

        // ###########################################################################################
        // Creates the target directory if needed and opens it in the native file explorer.
        // ###########################################################################################
        private void OpenDirectoryInFileExplorer(string directoryPath)
        {
            string normalizedPath = Path.GetFullPath(directoryPath);
            Directory.CreateDirectory(normalizedPath);

            if (OperatingSystem.IsWindows())
            {
                Process.Start(new ProcessStartInfo("explorer.exe", $"\"{normalizedPath}\"")
                {
                    UseShellExecute = true
                });
            }
            else if (OperatingSystem.IsMacOS())
            {
                Process.Start("open", normalizedPath);
            }
            else
            {
                Process.Start("xdg-open", normalizedPath);
            }
        }

        // ###########################################################################################
        // THE OSCILLOSCOPE'S SCREEN, CAPTURED OVER THE ACTIVE SCPI SESSION, AS PNG BYTES - or null, with
        // the reason in this tab's output. What the virtual oscilloscope's "Image capture" takes through
        // IBaselineScope.CaptureAsync (TabOscilloscope.Baselines.cs), into a draft or a collection. The
        // component info window saved it into the image folder until 2026-12-06 (owner decision, asked:
        // "Drop them" - its own capturing went).
        // ###########################################################################################
        public async Task<byte[]?> CaptureOscilloscopePngAsync(CancellationToken cancellationToken)
        {
            OscilloscopeSelectionSnapshot selectionSnapshot = this.CreateOscilloscopeSelectionSnapshot();
            if (!this.TryValidateOscilloscopeSelectionSnapshot(selectionSnapshot, writeWarnings: true))
            {
                return null;
            }

            bool enteredSemaphore = false;

            try
            {
                await this.thisOscilloscopeSessionSemaphore.WaitAsync(cancellationToken).ConfigureAwait(false);
                enteredSemaphore = true;

                if (!selectionSnapshot.HasActiveEstablishedSession || this.thisConnectedScopeClient == null)
                {
                    this.AppendOutputLine("Warning", "Connect to oscilloscope first");
                    return null;
                }

                await Dispatcher.UIThread.InvokeAsync(
                    () => this.SetOscilloscopeButtonsEnabled(false),
                    DispatcherPriority.Background);

                using var timeoutCts = new CancellationTokenSource(TimeSpan.FromSeconds(30));
                using var linkedCts = CancellationTokenSource.CreateLinkedTokenSource(
                    timeoutCts.Token,
                    cancellationToken);

                byte[] rawImageData = await this.QueryDumpImagePaletteAsync(
                    this.thisConnectedScopeClient,
                    selectionSnapshot.SelectedOscilloscope!,
                    linkedCts.Token).ConfigureAwait(false);

                if (!TryCreateBitmapFromScopeRawImageData(rawImageData, out Bitmap? capturedBitmap))
                {
                    this.AppendOutputLine("Warning", "Could not decode the oscilloscope image");
                    return null;
                }

                using (capturedBitmap)
                {
                    using var png = new MemoryStream();
                    capturedBitmap.Save(png, new PngBitmapEncoderOptions());
                    return png.ToArray();
                }
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                return null;
            }
            catch (OperationCanceledException)
            {
                await this.HandleOscilloscopeSessionFailureCoreAsync("Connection or SCPI communication timed out");
            }
            catch (Exception ex)
            {
                await this.HandleOscilloscopeSessionFailureCoreAsync(ex.Message);
            }
            finally
            {
                if (enteredSemaphore)
                {
                    this.thisOscilloscopeSessionSemaphore.Release();
                }

                await Dispatcher.UIThread.InvokeAsync(
                    () => this.SetOscilloscopeButtonsEnabled(true),
                    DispatcherPriority.Background);
            }

            return null;
        }

        // ###########################################################################################
        // Executes only the DumpImage palette command, logs the SCPI traffic, and returns the raw
        // binary block received from the oscilloscope.
        // ###########################################################################################
        private async Task<byte[]> QueryDumpImagePaletteAsync(
            IScopeClient scopeClient,
            OscilloscopeEntry selectedOscilloscope,
            CancellationToken cancellationToken)
        {
            this.AppendOutputLine("Debug", "---");
            this.AppendOutputLine("Debug", GetPaletteDescription(ScopeCommandPalette.DumpImage));

            string dumpImageCommand = ScopeCommandResolver.GetCommandText(selectedOscilloscope, ScopeCommand.DumpImage);
            if (string.IsNullOrWhiteSpace(dumpImageCommand))
            {
                throw new InvalidOperationException("No SCPI command text is defined for DumpImage");
            }

            this.AppendOutputLine("Debug", $"SCPI >> {dumpImageCommand}");

            byte[] rawData = await scopeClient.QueryBinaryBlockAsync(dumpImageCommand, cancellationToken).ConfigureAwait(false);

            this.AppendOutputLine("Debug", $"SCPI << <{rawData.Length} bytes binary>");
            return rawData;
        }

        // ###########################################################################################
        // Converts the raw oscilloscope DumpImage response into an Avalonia bitmap. The method first
        // strips a SCPI definite-length header when present, then falls back to the raw buffer.
        // ###########################################################################################
        private static bool TryCreateBitmapFromScopeRawImageData(byte[] rawImageData, [NotNullWhen(true)] out Bitmap? bitmap)
        {
            bitmap = null;

            try
            {
                if (ScopePayloadParser.TryExtractBinaryPayload(rawImageData, out byte[] payload) && payload.Length > 0)
                {
                    using var payloadStream = new MemoryStream(payload, writable: false);
                    bitmap = new Bitmap(payloadStream);
                    return true;
                }

                using var rawStream = new MemoryStream(rawImageData, writable: false);
                bitmap = new Bitmap(rawStream);
                return true;
            }
            catch
            {
                bitmap = null;
                return false;
            }
        }

    }
}
