using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Shapes;
using Avalonia.Input;
using Avalonia.Input.GestureRecognizers;
using Avalonia.Input.Platform;
using Avalonia.Interactivity;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Threading;
using Handlers.DataHandling;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Tabs.TabSchematics;
using Handlers.Geometry;

namespace CRT;

// ###########################################################################################
// Interactive KiCad trace calibration mode: aligning the KiCad geometry to the schematic
// image by dragging or nudging the calibration box, and persisting the result.
//
// Part of the TabSchematics partial class - see TabSchematics.axaml.cs for the tab overview.
// ###########################################################################################
public partial class TabSchematics
{
    private bool thisIsKiCadTraceCalibrationMode;

    // "Align KiCad" is on - Main hands it the keys pressed outside this tab (TakeKiCadCalibrationKey).
    internal bool IsAligningKiCad => this.thisIsKiCadTraceCalibrationMode;

    private double thisKiCadCalibrationImageLeft;

    private double thisKiCadCalibrationImageTop;

    private double thisKiCadCalibrationImageRight;

    private double thisKiCadCalibrationImageBottom;

    private double thisKiCadCalibrationStartImageLeft;

    private double thisKiCadCalibrationStartImageTop;

    private double thisKiCadCalibrationStartImageRight;

    private double thisKiCadCalibrationStartImageBottom;

    private LabelEditorDragMode thisKiCadTraceCalibrationDragMode;

    private Point thisKiCadTraceCalibrationDragStartPixelPoint;

    // ###########################################################################################
    // The pointer the calibration press captured to SchematicsContainer, held so the capture can
    // be released by whatever ends the drag - not only by OnSchematicsPointerReleased.
    //
    // The release handler only releases inside its "drag mode is not None" branch, and ESC
    // (CancelKiCadTraceCalibrationMode) and Apply (ApplyKiCadTraceCalibration) both clear that
    // mode while the button is still down. The release that follows then falls through to the
    // "not panning, so nothing to tear down" early return and the capture outlives the gesture,
    // routing every later pointer event to SchematicsContainer even once the pointer has left it -
    // the same fault the worklog-resize and worklog-drawing branches each carry a comment about
    // having already had to fix, recoverable only by switching board.
    // ###########################################################################################
    private IPointer? thisKiCadTraceCalibrationCapturedPointer;

    // ###########################################################################################
    // Releases the calibration drag's pointer capture, if one is still held. Safe to call when
    // nothing is captured, so every path that ends a calibration drag can call it unconditionally.
    // ###########################################################################################
    private void ReleaseKiCadTraceCalibrationPointerCapture()
    {
        this.thisKiCadTraceCalibrationCapturedPointer?.Capture(null);
        this.thisKiCadTraceCalibrationCapturedPointer = null;
    }

    // ###########################################################################################
    // What makes a calibration drag cheap: the overlay geometry is built ONCE, at the calibration
    // recorded here, and every pointer move after that only updates a matrix on the render control.
    //
    // The problem this solves, measured on a real board (451 nets, ~5,200 primitives): rebuilding
    // the overlay costs ~390-540 ms, essentially all of it in the per-net geometry loop
    // (SetGeometry is only ~15-20 ms). The per-net primitive cache cannot absorb any of it during
    // a drag, because the calibration values sit in its generation key (see KiCadOverlayCacheKeys)
    // - it recorded 0 hits and 451 MISSES on every single frame. So each frame rebuilt identical
    // shapes at slightly shifted coordinates.
    //
    // A calibration change is a pure affine transform though - scale, optional mirror, translate,
    // no rotation or shear - so the shift can be applied at draw time instead. That is exactly how
    // zoom and pan already behave here (KiCadOverlayRenderControl.ArrangeOverride deliberately does
    // not re-record primitives when only the transform changes). The matrix is derived by
    // Handlers/Geometry/KiCadCalibrationTransform, which is unit tested against the very same
    // world-to-local mapping the geometry was built with, so "transformed" and "rebuilt" provably
    // land in the same place.
    //
    // MEASURED before and after, on the same board, so the next person does not have to re-derive
    // any of it. Before: ~390-540 ms per drag frame, essentially all of it the per-net geometry
    // loop. After: ~0.7-1.0 ms in this handler, ~0.7 ms in SetGeometry and ~6 ms in the control's
    // Render - roughly 7 ms of measurable work per frame, with no rebuild at all.
    //
    // What is left is Avalonia rasterising the primitives themselves: Render reports drawing 5,853
    // of 5,853, because at calibration zoom the whole board is on screen and the viewport cull has
    // nothing to discard. It is NOT worth chasing with "cheaper geometry while dragging" - one was
    // tried (dropping zone fills) and measured as buying nothing, because the primitive count barely
    // moved.
    //
    // *** WHAT WAS STILL SLOW, AND WHAT WAS DONE ABOUT IT (owner report, 2026-11-06: "incredible slow.
    // It is slow when dragging one of the markers, and it seems not always to react when I use the
    // keys for fine-tuning"). *** Measured headlessly with real Skia on 250469's top (5,351
    // primitives) and the Open128's (3,752, 451 nets, 25 KiCad files), on a fast PC:
    //   - that raster: 35-65 ms a frame, every frame of a drag. The frames are now drawn from a
    //     picture of the traces, taken once (KiCadOverlayRenderControl.DrawFromSnapshot): 4.5-6.6 ms.
    //   - every arrow key rebuilt the overlay - 75 ms on 250469, 265 ms on the Open128, as a key's
    //     whole press 280-400 ms; ten repeats of a held key took 2.4-3.8 s, and Windows folds repeats
    //     not yet taken into one, which Avalonia raises as one key: presses were lost. A key moves the
    //     traces by this matrix now (ApplyKiCadTraceCalibrationKeyboardStep): 0.1-0.4 ms, ten repeats
    //     250-300 ms with the frames.
    //   - taking hold of the box and letting go of it each rebuilt it (letting go: 58 / 252 ms). Now
    //     neither does; a box resized or flipped is rebuilt once the input has gone quiet
    //     (SettleKiCadCalibrationOverlay), a box only moved never - it is drawn exactly as a rebuild
    //     draws it.
    //   - a rebuild itself asked the file system for every KiCad file once per net (the runtime cache
    //     scope's key - GetOrCreateCurrentKiCadRuntimeCacheScope): 261 ms on the Open128, 30 without.
    //   - the keys reached the box only while the keyboard was in this tab (Main.KeyIsForKiCadAlignment).
    //
    // These three say what the geometry on screen was built at - recorded by every build, dropped by
    // whatever replaces the geometry - and they stay between drags and keys, as the transform does:
    // HasValue on the reference is what says the geometry can be moved by a matrix at all.
    // ###########################################################################################
    private KiCadCalibrationValues? thisKiCadTraceCalibrationDragReferenceCalibration;

    private Rect thisKiCadTraceCalibrationDragReferenceWorldBounds;

    private Rect thisKiCadTraceCalibrationDragReferenceContentRect;

    // ###########################################################################################
    // The four calibration edges as the one value KiCadCalibrationGeometry works on, and back.
    //
    // The fields stay the storage - this is only the adapter that lets the maths live outside
    // the tab. Note the edges are passed through EXACTLY as stored, mirror-inverted ordering
    // included: KiCadCalibrationBox is built for that and derives its mirror flags from it.
    // ###########################################################################################
    private KiCadCalibrationBox GetKiCadCalibrationBox() =>
        new KiCadCalibrationBox(
            this.thisKiCadCalibrationImageLeft,
            this.thisKiCadCalibrationImageTop,
            this.thisKiCadCalibrationImageRight,
            this.thisKiCadCalibrationImageBottom);

    private void SetKiCadCalibrationBox(KiCadCalibrationBox box)
    {
        this.thisKiCadCalibrationImageLeft = box.Left;
        this.thisKiCadCalibrationImageTop = box.Top;
        this.thisKiCadCalibrationImageRight = box.Right;
        this.thisKiCadCalibrationImageBottom = box.Bottom;
    }

    private KiCadCalibrationBox GetKiCadCalibrationStartBox() =>
        new KiCadCalibrationBox(
            this.thisKiCadCalibrationStartImageLeft,
            this.thisKiCadCalibrationStartImageTop,
            this.thisKiCadCalibrationStartImageRight,
            this.thisKiCadCalibrationStartImageBottom);

    // ###########################################################################################
    // Applies saved KiCad mirror flags onto the calibration-box coordinates by swapping edges.
    // Calibration mode encodes mirroring by having Left>Right and/or Top>Bottom.
    // ###########################################################################################
    private void ApplyKiCadCalibrationMirrorFlagsToBox(bool mirrorX, bool mirrorY)
    {
        this.SetKiCadCalibrationBox(
            KiCadCalibrationGeometry.ApplyMirrorFlags(this.GetKiCadCalibrationBox(), mirrorX, mirrorY));
    }

    // ###########################################################################################
    // Applies keyboard move, expand, or shrink operations to the KiCad trace calibration box.
    // Arrow keys move by 1 px, Shift expands in the pressed direction, and Alt shrinks from
    // the opposite side of the pressed direction, matching the component label editor behavior.
    // ###########################################################################################
    private bool ApplyKiCadTraceCalibrationKeyboardStep(Key key, KeyModifiers modifiers)
    {
        if (!this.thisIsKiCadTraceCalibrationMode ||
            this.currentFullResBitmap == null ||
            this.thisKiCadTraceCalibrationDragMode != LabelEditorDragMode.None)
        {
            return false;
        }

        // The maths - which modifier does what, and the refusal to shrink the box to nothing -
        // is KiCadCalibrationGeometry's. This end only supplies the box and stores the result.
        if (!KiCadCalibrationGeometry.TryApplyKeyboardStep(
                this.GetKiCadCalibrationBox(),
                key,
                modifiers,
                out var updatedBox))
        {
            return false;
        }

        // A key held down repeats: from its second press on, the frames come from a picture of the
        // traces (KiCadOverlayRenderControl.DrawFromSnapshot) - a single press draws them as ever.
        bool isRepeating = this.thisKiCadCalibrationSettleTimer?.IsEnabled == true;

        this.SetKiCadCalibrationBox(updatedBox);

        // ###########################################################################################
        // *** A KEY MOVES THE TRACES BY A MATRIX, AS A DRAG DOES - IT REBUILDS NOTHING (owner report,
        // 2026-11-06: "it seems not always to react when I use the keys for fine-tuning"). ***
        // Every press rebuilt the whole overlay until then: measured on a fast PC, 75 ms on 250469's top
        // and 265 ms on the Open128's, so a key held down queued its repeats behind rebuilds - and
        // Windows folds repeats an application has not taken yet into one WM_KEYDOWN, which Avalonia
        // raises as one key, so presses were lost. A move by a key is a pure translation, drawn exactly as a rebuild
        // would draw it (KiCadCalibrationTransform.IsTranslationOnly); Shift and Alt resize, and the
        // overlay is rebuilt once the keys have gone quiet (SettleKiCadCalibrationOverlay).
        // ###########################################################################################
        if (this.RefreshKiCadTraceCalibrationDragOverlay() && isRepeating)
        {
            this.SchematicsKiCadOverlayCanvas.DrawFromSnapshot();
        }

        this.ScheduleKiCadCalibrationSettle();
        return true;
    }

    // ###########################################################################################
    // The overlay once the box has been let go of and no key has moved it for a moment: the
    // primitives drawn again instead of a picture of them, and - when the box was resized or
    // flipped rather than only moved - built again at the box as it now is, so a trace's width and a
    // pad's size and turn are what a rebuild works out (a matrix scales them along). A box only
    // moved is drawn exactly as a rebuild would draw it, and is left as it is.
    //
    // Waits for the input to go quiet rather than following every key and every release, as a
    // rebuild costs what the moves no longer do - and not while the box is held.
    // ###########################################################################################
    private DispatcherTimer? thisKiCadCalibrationSettleTimer;

    internal static readonly TimeSpan KiCadCalibrationSettleDelay = TimeSpan.FromMilliseconds(400);

    private void ScheduleKiCadCalibrationSettle()
    {
        this.thisKiCadCalibrationSettleTimer ??= new DispatcherTimer(
            KiCadCalibrationSettleDelay,
            DispatcherPriority.Background,
            (_, _) => this.SettleKiCadCalibrationOverlay());

        this.thisKiCadCalibrationSettleTimer.Stop();
        this.thisKiCadCalibrationSettleTimer.Start();
    }

    private void StopKiCadCalibrationSettle()
    {
        this.thisKiCadCalibrationSettleTimer?.Stop();
    }

    private void SettleKiCadCalibrationOverlay()
    {
        this.StopKiCadCalibrationSettle();

        if (!this.thisIsKiCadTraceCalibrationMode || this.thisKiCadTraceCalibrationDragMode != LabelEditorDragMode.None)
        {
            return;
        }

        this.SchematicsKiCadOverlayCanvas.StopDrawingFromSnapshot();

        if (!KiCadCalibrationTransform.IsTranslationOnly(this.SchematicsKiCadOverlayCanvas.OverlayTransform))
        {
            this.RefreshKiCadOverlay(forceImmediate: true);
        }
    }

    // ###########################################################################################
    // Enters interactive KiCad trace calibration mode and seeds the resize box from the currently
    // active calibration if one exists, otherwise from the default full-image KiCad bounds.
    // The temporary traces-and-pads visibility toggle always defaults to checked on entry.
    // ###########################################################################################
    private void BeginKiCadTraceCalibrationMode()
    {
        if (this.currentFullResBitmap == null || this.thisKiCadProject == null)
        {
            return;
        }

        var view = this.ResolveKiCadViewForCurrentSchematic();
        if (view == null)
        {
            return;
        }

        Rect imageBounds = this.BuildKiCadCalibrationImageBounds(view);

        this.thisKiCadCalibrationImageLeft = imageBounds.Left;
        this.thisKiCadCalibrationImageTop = imageBounds.Top;
        this.thisKiCadCalibrationImageRight = imageBounds.Right;
        this.thisKiCadCalibrationImageBottom = imageBounds.Bottom;

        // Load persisted (official, with any drafted override applied) mirror flags and re-apply
        // them onto the calibration box.
        string schematicName = this.GetCurrentSchematicName();
        var savedCalibration = this.ResolveEffectiveKiCadCalibration(schematicName);

        if (savedCalibration != null)
        {
            this.ApplyKiCadCalibrationMirrorFlagsToBox(savedCalibration.MirrorX, savedCalibration.MirrorY);
        }
        else
        {
            // First-time calibration for this schematic: imageBounds is the raw full-image
            // bounds, whose corners sit exactly on the image edges - reported directly as the
            // resize handles being clamped onto the viewport frame and hard to grab. Pull them
            // in so every handle starts comfortably inside the visible schematic. A schematic
            // that already has a saved calibration skips this entirely, so re-entering
            // calibration mode on an already-aligned board never moves the box the user set. In
            // from the image's content, its own empty border left out - a padded image's edges lie
            // past the panel at the first view (code review, 2026-11-18).
            this.SetKiCadCalibrationBox(
                KiCadCalibrationGeometry.InsetForInitialVisibility(
                    this.GetKiCadCalibrationBox(),
                    this.currentFullResBitmap.PixelSize.Width,
                    this.currentFullResBitmap.PixelSize.Height,
                    this.thisImageBlankBorder));
        }

        this.thisKiCadCalibrationStartImageLeft = this.thisKiCadCalibrationImageLeft;
        this.thisKiCadCalibrationStartImageTop = this.thisKiCadCalibrationImageTop;
        this.thisKiCadCalibrationStartImageRight = this.thisKiCadCalibrationImageRight;
        this.thisKiCadCalibrationStartImageBottom = this.thisKiCadCalibrationImageBottom;

        // Same one-sided exclusion as the label editor: worklog entry mode grabs the pointer
        // handlers first, so it has to be ended rather than left running underneath this.
        this.CancelWorklogEntryMode();

        this.thisKiCadTraceCalibrationDragMode = LabelEditorDragMode.None;

        // No trace drawing under another tool (TabSchematics.ViewTools.cs).
        this.SetDrawingTraces(false);
        this.thisIsKiCadTraceCalibrationMode = true;

        // No other picture or board while aligning (TabSchematics.LabelEditor.cs, UpdatePictureToolNavigationLock).
        this.UpdatePictureToolNavigationLock();

        // Entering the mode switches the active calibration source, so anything recorded from the
        // previous geometry is stale; the refresh at the end of this method records it afresh.
        this.StopKiCadCalibrationSettle();
        this.SchematicsKiCadOverlayCanvas.StopDrawingFromSnapshot();
        this.ClearKiCadTraceCalibrationDragTransform();

        this.CheckGlobalShowCalibrationTracesAndPads.IsChecked = true;

        // Hover hit-test caches bake in whichever calibration was active when they were built,
        // and entering calibration mode switches GetKiCadViewCalibration from the persisted box
        // to the live drag box - see InvalidateKiCadHoverHitTestCachesForCalibrationChange.
        this.InvalidateKiCadHoverHitTestCachesForCalibrationChange();

        this.UpdateInteractiveCadTraceHoverModeUi();
        this.SchematicsContainer.Focus();
        this.Focus();
        this.RefreshKiCadOverlay(forceImmediate: true);
        this.UpdateSchematicsHoverUi(new Point(0, 0));
        this.FollowPictureTool();

        Logger.Info($"KiCad trace calibration mode enabled for schematic [{this.GetCurrentSchematicName()}]");
    }

    // ###########################################################################################
    // Cancels the current interactive KiCad trace calibration session and restores the persisted
    // calibration without writing anything to disk.
    // ###########################################################################################
    private void CancelKiCadTraceCalibrationMode()
    {
        this.StopKiCadCalibrationSettle();
        this.SchematicsKiCadOverlayCanvas.StopDrawingFromSnapshot();
        this.ClearKiCadTraceCalibrationDragTransform();

        // ESC can arrive with the button still down, mid-drag. Clearing the drag mode below is what
        // makes the eventual PointerReleased skip its own release, so the capture has to go here.
        this.ReleaseKiCadTraceCalibrationPointerCapture();

        this.thisIsKiCadTraceCalibrationMode = false;
        this.UpdatePictureToolNavigationLock();
        this.thisKiCadTraceCalibrationDragMode = LabelEditorDragMode.None;
        this.thisKiCadCalibrationImageLeft = 0.0;
        this.thisKiCadCalibrationImageTop = 0.0;
        this.thisKiCadCalibrationImageRight = 0.0;
        this.thisKiCadCalibrationImageBottom = 0.0;
        this.thisKiCadCalibrationStartImageLeft = 0.0;
        this.thisKiCadCalibrationStartImageTop = 0.0;
        this.thisKiCadCalibrationStartImageRight = 0.0;
        this.thisKiCadCalibrationStartImageBottom = 0.0;

        this.CheckGlobalShowCalibrationTracesAndPads.IsChecked = true;

        // Same reasoning as on entry: leaving calibration mode switches the active calibration
        // back to the persisted box, and any cache built against the live drag box must go with it.
        this.InvalidateKiCadHoverHitTestCachesForCalibrationChange();

        this.UpdateInteractiveCadTraceHoverModeUi();
        this.RefreshKiCadOverlay(forceImmediate: true);
        this.SchematicsContainer.Focus();
        this.FollowPictureTool();

        Logger.Info("KiCad trace calibration mode canceled");
    }

    // ###########################################################################################
    // Saves the current interactive KiCad trace calibration box into the current board's draft
    // (session 2c - NOT into the board JSON directly any more; see KiCadCalibrationDraftWriter's
    // own header for why) and then exits calibration mode so the persisted transform becomes the
    // active transform immediately - ResolveEffectiveKiCadCalibration reads the draft's row back
    // out the moment RefreshKiCadOverlay below asks for it.
    //
    // Async since the save goes through the draft held in memory (2026-10-25), so guarded as a whole:
    // an async void has no caller to catch for it.
    //
    // `thenAlign`: "Done - next picture" - the picture aligned next once this is saved
    // (TabSchematics.PictureTools.cs, AlignNextAfterSave).
    // ###########################################################################################
    private async void ApplyKiCadTraceCalibration(string? thenAlign = null)
    {
        try
        {
            await this.ApplyKiCadTraceCalibrationAsync(thenAlign);
        }
        catch (Exception ex)
        {
            Logger.Critical($"Saving the KiCad calibration failed - [{ex}]");
        }
    }

    private async Task ApplyKiCadTraceCalibrationAsync(string? thenAlign)
    {
        if (!this.thisIsKiCadTraceCalibrationMode || this.currentFullResBitmap == null)
        {
            return;
        }

        // Nothing rebuilt while the box is saved: the mode ends with a rebuild of its own.
        this.StopKiCadCalibrationSettle();

        string schematicName = this.GetCurrentSchematicName();
        string cacheKey = this.MainWindow?.GetCurrentBoardEntry()?.ExcelDataFile?.Trim() ?? string.Empty;
        string cadName = this.schematicByName.TryGetValue(schematicName, out var entry)
            ? entry.CadName?.Trim() ?? string.Empty
            : string.Empty;

        if ((string.IsNullOrWhiteSpace(cacheKey) && this.KiCadCalibrationSaveOverrideForTests is null) || string.IsNullOrWhiteSpace(schematicName))
        {
            return;
        }

        double left = Math.Min(this.thisKiCadCalibrationImageLeft, this.thisKiCadCalibrationImageRight);
        double right = Math.Max(this.thisKiCadCalibrationImageLeft, this.thisKiCadCalibrationImageRight);
        double top = Math.Min(this.thisKiCadCalibrationImageTop, this.thisKiCadCalibrationImageBottom);
        double bottom = Math.Max(this.thisKiCadCalibrationImageTop, this.thisKiCadCalibrationImageBottom);

        bool mirrorX = this.thisKiCadCalibrationImageLeft > this.thisKiCadCalibrationImageRight;
        bool mirrorY = this.thisKiCadCalibrationImageTop > this.thisKiCadCalibrationImageBottom;

        double scaleX = (right - left) / this.currentFullResBitmap.PixelSize.Width;
        double scaleY = (bottom - top) / this.currentFullResBitmap.PixelSize.Height;
        double offsetX = left;
        double offsetY = top;

        // ###########################################################################################
        // *** SAVED THROUGH THE ORDINARY SIDECAR WRITER (Phase 6, 2026-09-23). ***
        //
        // This used to build a BoardDraft row in the "eleventh section" - KiCadCalibrations, which
        // existed ONLY because a draft was a delta list and a calibration had nowhere else to go.
        // It always had a published home: the JSON sidecar's "KiCad calibration points" root, which
        // BoardComponentHighlightStorage reads and writes and which the SERVER already publishes
        // into.
        //
        // A draft folder now carries an ordinary sidecar, so a drafted calibration is written by
        // exactly the same call a published one is, pointed at the draft's own workbook. The
        // eleventh section, ResolveEffectiveCalibration and ApplyCalibrationSave all retire with
        // this change - there is no draft-specific calibration mechanism left.
        //
        // The draft is seeded first when there is none, for the same reason the label editor's save
        // seeds: a draft is a complete copy of the published board, and starting an empty one would
        // read as "every published row deleted".
        //
        // *** THROUGH THE DRAFT HELD IN MEMORY (CRT 4.0 step 1, 2026-10-25 - DraftEdits). *** The
        // calibration lands on the draft every editor shows, so the Drafts tab's table and its undo
        // know of it, and a save that cannot be made is taken back out - calibration mode then stays
        // on with the error, so nothing the user set up is lost. Under this window's overlay, so the
        // box cannot be dragged on, nor Apply pressed again, while it saves.
        // ###########################################################################################
        var calibration = new KiCadCalibrationEntry
        {
            SchematicName = schematicName,
            CadName = cadName,
            OffsetX = offsetX,
            OffsetY = offsetY,
            ScaleX = scaleX,
            ScaleY = scaleY,
            MirrorX = mirrorX,
            MirrorY = mirrorY,
        };

        // The alignment this one replaces, as the change finds it - what the marks KiCad drew are told by.
        KiCadCalibrationEntry? alignedFrom = null;

        string? failure = this.KiCadCalibrationSaveOverrideForTests is { } saveForTests
            ? await saveForTests(calibration)
            : await BusyOverlay.RunLocalAsync<string?>(this, CrtWaitWording.SavingDraft, async () =>
        {
            if (!DraftBoardSource.HasDraft(DraftManager.DraftsRoot, cacheKey))
            {
                // The published FILE as it is now - DraftSeeder.SeedFromPublishedFile, which every
                // seeding save path shares.
                string draftsRoot = DraftManager.DraftsRoot;
                string dataRoot = DataManager.DataRoot;

                DraftSeedResult seeded = await Task.Run(() => DraftSeeder.SeedFromPublishedFile(draftsRoot, dataRoot, cacheKey));

                if (!seeded.Created)
                {
                    Logger.Warning($"KiCad calibration save failed - could not seed a draft: [{seeded.Reason}]");
                    return "Could not create a draft to save into.";
                }
            }

            DraftWorkbookEditOutcome outcome = await DraftEdits.ApplyAndSaveAsync(
                cacheKey,
                DraftStepWording.Calibration(schematicName),
                content =>
                {
                    alignedFrom = content.Calibrations.FirstOrDefault(row => string.Equals(row.SchematicName?.Trim(), schematicName?.Trim(), StringComparison.OrdinalIgnoreCase));
                    return content with { Calibrations = KiCadCalibrationList.With(content.Calibrations, calibration) };
                });

            return outcome == DraftWorkbookEditOutcome.Saved
                ? null
                : DraftSaveWording.EditNotSaved(outcome);
        });

        if (failure is not null)
        {
            Logger.Warning($"KiCad calibration save failed - [{failure}]");
            _ = this.ShowDialogAsync(this.BuildKiCadCalibrationSaveFailedDialog(failure));
            return;
        }

        // ###########################################################################################
        // *** THE DRAFTS TAB HAS TO APPEAR HERE TOO (owner report, 2026-09-23). ***
        //
        // Calibrating seeds a draft for a published board exactly as a component or label edit
        // does - the seeding is a dozen lines above this - so it can be the moment a board gains
        // its first draft. It does NOT go through Main.ReloadCurrentBoardFromDisk, which is where
        // the other two editors get this for free: a calibration lives in the JSON sidecar rather
        // than in BoardData, so this path deliberately refreshes its own overlay instead of
        // reloading the board. That saving is exactly why the tab was missed here.
        // ###########################################################################################
        this.MainWindow?.ApplyContributeTabState();

        this.StopKiCadCalibrationSettle();
        this.SchematicsKiCadOverlayCanvas.StopDrawingFromSnapshot();
        this.ClearKiCadTraceCalibrationDragTransform();

        // Same reason as the cancel path: Apply can be reached from the keyboard while a drag is
        // still live, and clearing the drag mode below stops PointerReleased releasing it.
        this.ReleaseKiCadTraceCalibrationPointerCapture();

        this.thisIsKiCadTraceCalibrationMode = false;
        this.UpdatePictureToolNavigationLock();
        this.thisKiCadTraceCalibrationDragMode = LabelEditorDragMode.None;
        this.CheckGlobalShowCalibrationTracesAndPads.IsChecked = true;

        // The bug this fixes: the newly-saved calibration takes effect for RENDERING immediately
        // (RefreshKiCadOverlay recomputes every primitive on every call), but the hover hit-test
        // caches do not recompute - they are built once and served from a dictionary keyed by
        // schematic/pcb identity only, never by calibration. Without this, hover kept testing
        // against whichever calibration (live drag box, or the pre-calibration persisted one) was
        // active the first time hover ran, so a freshly-calibrated schematic highlighted nothing
        // where the visible traces now are, until the app restarted and rebuilt the caches fresh.
        this.InvalidateKiCadHoverHitTestCachesForCalibrationChange();

        this.UpdateInteractiveCadTraceHoverModeUi();
        this.RefreshKiCadOverlay(forceImmediate: true);
        this.SchematicsContainer.Focus();

        // Aligned with Done on a picture the Contribute tab asked for - told BEFORE the tool's end is,
        // so Main marks it once the tool hands back (2026-11-01; Main.PictureTools.cs).
        if (this.thisToolFromWorkspace)
        {
            string imageFile = entry?.SchematicImageFile?.Trim() ?? string.Empty;
            this.AlignedFromWorkspace?.Invoke(this, (schematicName, imageFile, alignedFrom));
        }

        if (thenAlign is null)
        {
            this.FollowPictureTool();
        }
        else
        {
            this.AlignNextAfterSave(thenAlign);
        }

        Logger.Info(
            $"KiCad trace calibration saved for schematic [{schematicName}] " +
            $"OffsetX=[{offsetX.ToString("0.######", CultureInfo.InvariantCulture)}] " +
            $"OffsetY=[{offsetY.ToString("0.######", CultureInfo.InvariantCulture)}] " +
            $"ScaleX=[{scaleX.ToString("0.######", CultureInfo.InvariantCulture)}] " +
            $"ScaleY=[{scaleY.ToString("0.######", CultureInfo.InvariantCulture)}] " +
            $"MirrorX=[{mirrorX}] MirrorY=[{mirrorY}]");
    }

    // ###########################################################################################
    // Builds the current KiCad calibration box in image-pixel coordinates by mapping the active
    // KiCad view bounds through the currently active calibration.
    // ###########################################################################################
    private Rect BuildKiCadCalibrationImageBounds(KiCadProjectView view)
    {
        if (this.currentFullResBitmap == null)
        {
            return default;
        }

        Rect worldBounds;
        string currentSchematicName = this.GetCurrentSchematicName();

        if (string.Equals(view.Type, "pcb_top", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(view.Type, "pcb_bottom", StringComparison.OrdinalIgnoreCase))
        {
            if (view.SourceIndex < 0 || view.SourceIndex >= this.thisKiCadProject!.Root.Pcb.Count)
            {
                return new Rect(0, 0, this.currentFullResBitmap.PixelSize.Width, this.currentFullResBitmap.PixelSize.Height);
            }

            worldBounds = this.GetKiCadPcbWorldBounds(this.thisKiCadProject.Root.Pcb[view.SourceIndex]);
        }
        else
        {
            if (view.SourceIndex < 0 || view.SourceIndex >= this.thisKiCadProject!.Root.Schematics.Count)
            {
                return new Rect(0, 0, this.currentFullResBitmap.PixelSize.Width, this.currentFullResBitmap.PixelSize.Height);
            }

            worldBounds = this.GetKiCadSchematicWorldBounds(this.thisKiCadProject.Root.Schematics[view.SourceIndex]);
        }

        if (worldBounds.Width <= 0 || worldBounds.Height <= 0)
        {
            return new Rect(0, 0, this.currentFullResBitmap.PixelSize.Width, this.currentFullResBitmap.PixelSize.Height);
        }

        var calibration = KiCadViewCalibration.Identity;

        var effectiveCalibration = this.ResolveEffectiveKiCadCalibration(currentSchematicName);
        if (effectiveCalibration != null)
        {
            calibration = new KiCadViewCalibration
            {
                OffsetX = effectiveCalibration.OffsetX,
                OffsetY = effectiveCalibration.OffsetY,
                ScaleX = effectiveCalibration.ScaleX,
                ScaleY = effectiveCalibration.ScaleY,
                MirrorX = effectiveCalibration.MirrorX,
                MirrorY = effectiveCalibration.MirrorY
            };
        }

        Point topLeft = this.MapKiCadWorldToImagePixel(worldBounds.Left, worldBounds.Top, worldBounds, calibration);
        Point topRight = this.MapKiCadWorldToImagePixel(worldBounds.Right, worldBounds.Top, worldBounds, calibration);
        Point bottomLeft = this.MapKiCadWorldToImagePixel(worldBounds.Left, worldBounds.Bottom, worldBounds, calibration);
        Point bottomRight = this.MapKiCadWorldToImagePixel(worldBounds.Right, worldBounds.Bottom, worldBounds, calibration);

        double left = new[] { topLeft.X, topRight.X, bottomLeft.X, bottomRight.X }.Min();
        double right = new[] { topLeft.X, topRight.X, bottomLeft.X, bottomRight.X }.Max();
        double top = new[] { topLeft.Y, topRight.Y, bottomLeft.Y, bottomRight.Y }.Min();
        double bottom = new[] { topLeft.Y, topRight.Y, bottomLeft.Y, bottomRight.Y }.Max();

        return new Rect(left, top, Math.Max(1.0, right - left), Math.Max(1.0, bottom - top));
    }

    // ###########################################################################################
    // Maps one KiCad world coordinate directly into image-pixel coordinates using the current
    // non-affine box calibration model.
    // ###########################################################################################
    private Point MapKiCadWorldToImagePixel(
        double worldX,
        double worldY,
        Rect worldBounds,
        KiCadViewCalibration calibration)
    {
        if (this.currentFullResBitmap == null || worldBounds.Width <= 0 || worldBounds.Height <= 0)
        {
            return default;
        }

        // The one mapping - "Mark all automatically" places its rectangles with it too.
        return KiCadFootprintMarks.WorldToImagePixel(
            worldX,
            worldY,
            worldBounds,
            new KiCadCalibrationValues(calibration.ScaleX, calibration.ScaleY, calibration.OffsetX, calibration.OffsetY, calibration.MirrorX, calibration.MirrorY),
            this.currentFullResBitmap.PixelSize.Width,
            this.currentFullResBitmap.PixelSize.Height);
    }

    // ###########################################################################################
    // Converts an image-pixel rectangle into schematic-local coordinates so the calibration border
    // can be drawn on top of the current image using the same mapping as other overlays.
    // ###########################################################################################
    private Rect ConvertImagePixelRectToLocalRect(Rect imagePixelRect)
    {
        if (this.currentFullResBitmap == null ||
            this.currentFullResBitmap.PixelSize.Width <= 0 ||
            this.currentFullResBitmap.PixelSize.Height <= 0)
        {
            return default;
        }

        var contentRect = this.GetImageContentRect();

        double x = contentRect.X + ((imagePixelRect.X / this.currentFullResBitmap.PixelSize.Width) * contentRect.Width);
        double y = contentRect.Y + ((imagePixelRect.Y / this.currentFullResBitmap.PixelSize.Height) * contentRect.Height);
        double width = (imagePixelRect.Width / this.currentFullResBitmap.PixelSize.Width) * contentRect.Width;
        double height = (imagePixelRect.Height / this.currentFullResBitmap.PixelSize.Height) * contentRect.Height;

        return new Rect(x, y, width, height);
    }

    // ###########################################################################################
    // Builds the visible KiCad calibration border box and explicit corner/side handle markers so the
    // user can see where resize interaction is available while aligning the temporary KiCad overlay.
    // The border is drawn slightly outside the actual KiCad data bounds to avoid covering details.
    // ###########################################################################################
    private KiCadOverlayPrimitive BuildKiCadCalibrationBoxPrimitive()
    {
        Rect thisBorderImageRect = this.GetKiCadCalibrationBorderImageRect();
        Rect thisLocalRect = this.ConvertImagePixelRectToLocalRect(thisBorderImageRect);

        double thisScale = Math.Max(0.0001, this.schematicsMatrix.M11);
        double thisHandleSize = Math.Clamp(10.0 / thisScale, 5.0, 12.0);
        double thisHalfHandleSize = thisHandleSize / 2.0;

        // IndianRed, matching the worklog/selection accent used elsewhere in this tab - asked for
        // directly in place of the original solid LimeGreen, which read as just another trace
        // colour rather than as the calibration tool's own overlay. The border is dashed so it is
        // visually distinct from both KiCad copper and the solid worklog-area rectangles; the
        // handles stay solid squares since dashing a mark this small would leave it barely visible.
        var thisHandleBrush = new SolidColorBrush(Colors.IndianRed, 1.0);
        var thisBorderPen = new Pen(thisHandleBrush, 1.0) { DashStyle = DashStyle.Dash };

        var thisHandleCenters = new[]
        {
        new Point(thisLocalRect.Left, thisLocalRect.Top),
        new Point(thisLocalRect.Center.X, thisLocalRect.Top),
        new Point(thisLocalRect.Right, thisLocalRect.Top),
        new Point(thisLocalRect.Right, thisLocalRect.Center.Y),
        new Point(thisLocalRect.Right, thisLocalRect.Bottom),
        new Point(thisLocalRect.Center.X, thisLocalRect.Bottom),
        new Point(thisLocalRect.Left, thisLocalRect.Bottom),
        new Point(thisLocalRect.Left, thisLocalRect.Center.Y)
    };

        // One StreamGeometry holding both the border figure and the eight handle figures, exactly
        // as before - RefreshKiCadCalibrationBoxPrimitiveOnly and the full rebuild path both rely
        // on the calibration box being exactly one primitive, always last (see that method's own
        // header), so the border and handles cannot become two separate primitives.
        //
        // Each figure's own isFilled controls whether IT is filled when the geometry is drawn with
        // a non-null Fill brush - it is a per-figure flag, not a per-geometry one, so the border can
        // stay unfilled (isFilled: false) while the handles are filled (isFilled: true) within this
        // one geometry/one DrawGeometry call. The border is stroked with the dashed pen; the shared
        // Pen also strokes the handle squares' 1px edge, but at handle size that dash is not visible
        // against the filled square underneath it. The original code built each handle primitive
        // with Fill set but folded every figure's isFilled through "Fill != null" against the WRONG
        // (per-sub-primitive) Fill, then discarded all of that and drew the combined geometry with
        // Fill = null - so the handles were never actually filled despite the Fill assignment
        // implying they should be. This restores what that assignment always intended.
        var thisGeometry = new StreamGeometry();

        using (var thisGeometryContext = thisGeometry.Open())
        {
            thisGeometryContext.BeginFigure(thisLocalRect.TopLeft, isFilled: false);
            thisGeometryContext.LineTo(thisLocalRect.TopRight);
            thisGeometryContext.LineTo(thisLocalRect.BottomRight);
            thisGeometryContext.LineTo(thisLocalRect.BottomLeft);
            thisGeometryContext.EndFigure(isClosed: true);

            foreach (var thisHandleCenter in thisHandleCenters)
            {
                var thisHandleRect = new Rect(
                    thisHandleCenter.X - thisHalfHandleSize,
                    thisHandleCenter.Y - thisHalfHandleSize,
                    thisHandleSize,
                    thisHandleSize);

                thisGeometryContext.BeginFigure(thisHandleRect.TopLeft, isFilled: true);
                thisGeometryContext.LineTo(thisHandleRect.TopRight);
                thisGeometryContext.LineTo(thisHandleRect.BottomRight);
                thisGeometryContext.LineTo(thisHandleRect.BottomLeft);
                thisGeometryContext.EndFigure(isClosed: true);
            }
        }

        // Drawn where it is built, whatever OverlayTransform moves the traces by - it is built at the
        // box's true place on every move (KiCadOverlayPrimitive.DrawnUntransformed).
        return new KiCadOverlayPrimitive
        {
            Kind = KiCadOverlayPrimitiveKind.Geometry,
            Geometry = thisGeometry,
            Pen = thisBorderPen,
            Fill = thisHandleBrush,
            DrawnUntransformed = true
        };
    }

    // ###########################################################################################
    // Returns true when the pointer is inside the currently visible KiCad calibration rectangle.
    // This is used for move-drag behavior while calibration mode is active.
    // ###########################################################################################
    private bool IsPointerInsideCurrentKiCadCalibrationBounds(Point pointerInContainer)
    {
        if (!this.thisIsKiCadTraceCalibrationMode)
        {
            return false;
        }

        if (!this.TryGetSchematicsImagePixelPoint(pointerInContainer, out var pixelPoint))
        {
            return false;
        }

        double left = Math.Min(this.thisKiCadCalibrationImageLeft, this.thisKiCadCalibrationImageRight);
        double right = Math.Max(this.thisKiCadCalibrationImageLeft, this.thisKiCadCalibrationImageRight);
        double top = Math.Min(this.thisKiCadCalibrationImageTop, this.thisKiCadCalibrationImageBottom);
        double bottom = Math.Max(this.thisKiCadCalibrationImageTop, this.thisKiCadCalibrationImageBottom);

        return pixelPoint.X >= left &&
               pixelPoint.X <= right &&
               pixelPoint.Y >= top &&
               pixelPoint.Y <= bottom;
    }

    // ###########################################################################################
    // Builds the visual calibration-border rectangle in image-pixel space.
    // The border is intentionally expanded slightly outside the actual KiCad data bounds so the
    // visible box and handles do not sit directly on top of traces and pads.
    // ###########################################################################################
    private Rect GetKiCadCalibrationBorderImageRect()
    {
        const double thisBorderPaddingPixels = 10.0;

        double thisLeft = Math.Min(this.thisKiCadCalibrationImageLeft, this.thisKiCadCalibrationImageRight);
        double thisRight = Math.Max(this.thisKiCadCalibrationImageLeft, this.thisKiCadCalibrationImageRight);
        double thisTop = Math.Min(this.thisKiCadCalibrationImageTop, this.thisKiCadCalibrationImageBottom);
        double thisBottom = Math.Max(this.thisKiCadCalibrationImageTop, this.thisKiCadCalibrationImageBottom);

        double thisExpandedLeft = thisLeft - thisBorderPaddingPixels;
        double thisExpandedTop = thisTop - thisBorderPaddingPixels;
        double thisExpandedRight = thisRight + thisBorderPaddingPixels;
        double thisExpandedBottom = thisBottom + thisBorderPaddingPixels;

        if (this.currentFullResBitmap != null)
        {
            thisExpandedLeft = Math.Clamp(thisExpandedLeft, 0.0, this.currentFullResBitmap.PixelSize.Width);
            thisExpandedTop = Math.Clamp(thisExpandedTop, 0.0, this.currentFullResBitmap.PixelSize.Height);
            thisExpandedRight = Math.Clamp(thisExpandedRight, 0.0, this.currentFullResBitmap.PixelSize.Width);
            thisExpandedBottom = Math.Clamp(thisExpandedBottom, 0.0, this.currentFullResBitmap.PixelSize.Height);
        }

        return new Rect(
            thisExpandedLeft,
            thisExpandedTop,
            Math.Max(1.0, thisExpandedRight - thisExpandedLeft),
            Math.Max(1.0, thisExpandedBottom - thisExpandedTop));
    }

    // ###########################################################################################
    // Tries to resolve which KiCad calibration resize handle is under the pointer so the box can
    // be resized from edges or corners and flipped naturally by dragging across opposite sides.
    // Hit-testing uses the expanded visual border rectangle so the handles match what is drawn.
    // ###########################################################################################
    private bool TryGetKiCadTraceCalibrationHandleAtContainerPoint(
        Point pointerInContainer,
        out LabelEditorDragMode dragMode)
    {
        dragMode = LabelEditorDragMode.None;

        if (!this.thisIsKiCadTraceCalibrationMode ||
            this.currentFullResBitmap == null)
        {
            return false;
        }

        if (!RectGeometry.TryInvert(this.schematicsMatrix, out var thisInverseMatrix))
        {
            return false;
        }

        var thisLocalPoint = new Point(
            (pointerInContainer.X * thisInverseMatrix.M11) + (pointerInContainer.Y * thisInverseMatrix.M21) + thisInverseMatrix.M31,
            (pointerInContainer.X * thisInverseMatrix.M12) + (pointerInContainer.Y * thisInverseMatrix.M22) + thisInverseMatrix.M32);

        var thisContentRect = this.GetImageContentRect();
        if (thisContentRect.Width <= 0 || thisContentRect.Height <= 0 || !thisContentRect.Contains(thisLocalPoint))
        {
            return false;
        }

        Rect thisBorderImageRect = this.GetKiCadCalibrationBorderImageRect();
        Rect thisLocalRect = this.ConvertImagePixelRectToLocalRect(thisBorderImageRect);
        double thisScale = Math.Max(0.0001, this.schematicsMatrix.M11);

        foreach (var thisHitTarget in LabelEditorGeometry.BuildLabelEditorHandleHitRects(thisLocalRect, thisScale))
        {
            if (!thisHitTarget.HitRect.Contains(thisLocalPoint))
            {
                continue;
            }

            dragMode = thisHitTarget.DragMode;
            return true;
        }

        return false;
    }

    // ###########################################################################################
    // Remaps a visually hit KiCad calibration handle to the underlying stored edge/corner definition.
    // This keeps resize behavior correct after horizontal and/or vertical flips, because the visible
    // top-left corner may no longer correspond to the stored left/top values.
    //
    // The mapping itself is KiCadCalibrationGeometry.RemapDragModeForFlip - eight handles across
    // four flip states, which is exactly the kind of table that needs tests rather than eyes.
    // ###########################################################################################
    private LabelEditorDragMode RemapKiCadTraceCalibrationDragModeForCurrentFlip(LabelEditorDragMode dragMode) =>
        KiCadCalibrationGeometry.RemapDragModeForFlip(this.GetKiCadCalibrationBox(), dragMode);

    // ###########################################################################################
    // Starts a KiCad calibration move or resize drag by capturing both the pointer start pixel and
    // the current box edges so drag updates remain stable and do not accumulate rounding drift.
    // Visual resize handles are remapped to the stored flipped edge/corner definition first.
    // ###########################################################################################
    private void StartKiCadTraceCalibrationDrag(Point startPixelPoint, LabelEditorDragMode dragMode)
    {
        this.thisKiCadTraceCalibrationDragMode =
            dragMode == LabelEditorDragMode.Move
                ? LabelEditorDragMode.Move
                : this.RemapKiCadTraceCalibrationDragModeForCurrentFlip(dragMode);

        this.thisKiCadTraceCalibrationDragStartPixelPoint = startPixelPoint;
        this.thisKiCadCalibrationStartImageLeft = this.thisKiCadCalibrationImageLeft;
        this.thisKiCadCalibrationStartImageTop = this.thisKiCadCalibrationImageTop;
        this.thisKiCadCalibrationStartImageRight = this.thisKiCadCalibrationImageRight;
        this.thisKiCadCalibrationStartImageBottom = this.thisKiCadCalibrationImageBottom;

        // The box held: no rebuild waits for it to be let go of meanwhile.
        this.StopKiCadCalibrationSettle();

        // A rebuild only when there is no geometry to move - nothing recorded by
        // NoteKiCadOverlayBuiltCalibration. Geometry built at ANY earlier box is as good as geometry
        // built at this one: every move is a matrix from the calibration it was built at, whatever
        // that was (2026-11-06 - with keys and drags moving the box by the matrix, a rebuild here is one
        // at a new calibration: 70 ms on 250469's top on a fast PC, every time the box was taken hold of).
        if (this.thisKiCadTraceCalibrationDragReferenceCalibration == null)
        {
            this.RefreshKiCadOverlay(forceImmediate: true);
        }
    }

    // ###########################################################################################
    // Updates the temporary KiCad calibration box during drag. Moving preserves the box size while
    // resize modes allow edge crossing so horizontal and vertical flipping happen automatically.
    // ###########################################################################################
    private void UpdateKiCadTraceCalibrationDrag(Point currentPixelPoint)
    {
        if (!this.thisIsKiCadTraceCalibrationMode ||
            this.thisKiCadTraceCalibrationDragMode == LabelEditorDragMode.None)
        {
            return;
        }

        // Offset from where the drag STARTED, applied to the box as it stood then - not an
        // increment on the current box. See KiCadCalibrationGeometry.ApplyDrag for why.
        double dx = currentPixelPoint.X - this.thisKiCadTraceCalibrationDragStartPixelPoint.X;
        double dy = currentPixelPoint.Y - this.thisKiCadTraceCalibrationDragStartPixelPoint.Y;

        this.SetKiCadCalibrationBox(
            KiCadCalibrationGeometry.ApplyDrag(
                this.GetKiCadCalibrationStartBox(),
                this.thisKiCadTraceCalibrationDragMode,
                dx,
                dy));

        // The frames of the drag drawn from a picture of the traces - taken at the first move, kept
        // while it fits (KiCadOverlayRenderControl.DrawFromSnapshot).
        if (this.RefreshKiCadTraceCalibrationDragOverlay())
        {
            this.SchematicsKiCadOverlayCanvas.DrawFromSnapshot();
        }
    }

    // ###########################################################################################
    // Redraws the calibration overlay during a drag WITHOUT rebuilding the trace/pad geometry.
    //
    // The traces were built once at the drag's starting calibration; this only works out how that
    // geometry has to be shifted and scaled to match the box's current position, hands the result
    // to the render control as a matrix, and rebuilds the box/handles (which are a handful of
    // rectangles, not thousands of primitives).
    //
    // Falls back to a full rebuild whenever the delta cannot be built - no reference recorded yet,
    // or a degenerate calibration. Correct output always wins over a fast one. True when the traces
    // were moved by the matrix - what a picture of them can follow (DrawFromSnapshot), where a
    // rebuild is new primitives a picture would have to be taken of again.
    // ###########################################################################################
    private bool RefreshKiCadTraceCalibrationDragOverlay()
    {
        if (!this.TryApplyKiCadTraceCalibrationDragTransform())
        {
            this.RefreshKiCadOverlay(forceImmediate: true);
            return false;
        }

        this.RefreshKiCadCalibrationBoxPrimitiveOnly();
        return true;
    }

    // ###########################################################################################
    // Works out the drag-time overlay transform and applies it, returning false when there is no
    // usable reference to transform from.
    // ###########################################################################################
    private bool TryApplyKiCadTraceCalibrationDragTransform()
    {
        if (this.thisKiCadTraceCalibrationDragReferenceCalibration == null ||
            this.currentFullResBitmap == null)
        {
            return false;
        }

        var current = this.GetKiCadViewCalibration(this.GetCurrentSchematicName());

        if (!KiCadCalibrationTransform.TryBuildDeltaTransform(
                this.thisKiCadTraceCalibrationDragReferenceCalibration.Value,
                new KiCadCalibrationValues(
                    current.ScaleX,
                    current.ScaleY,
                    current.OffsetX,
                    current.OffsetY,
                    current.MirrorX,
                    current.MirrorY),
                this.thisKiCadTraceCalibrationDragReferenceWorldBounds,
                this.thisKiCadTraceCalibrationDragReferenceContentRect,
                this.currentFullResBitmap.PixelSize.Width,
                this.currentFullResBitmap.PixelSize.Height,
                out var transform))
        {
            return false;
        }

        this.SchematicsKiCadOverlayCanvas.OverlayTransform = transform;
        return true;
    }

    // ###########################################################################################
    // Records the calibration (and the world/content rects) that the overlay geometry currently on
    // screen was built against, so a drag can transform that geometry instead of rebuilding it.
    //
    // Called from both render paths rather than from the drag, because only the render knows what
    // it actually baked in - and a rebuild triggered by anything else mid-drag (a hover, a
    // background net cache finishing) must re-point the reference at the new geometry, or the next
    // move would transform from a calibration that is no longer on screen.
    //
    // It also clears any transform already applied: the geometry has just been rebuilt at the
    // current calibration, so it needs no shifting, and leaving a stale matrix on the control would
    // double-apply the drag so far.
    // ###########################################################################################
    private void NoteKiCadOverlayBuiltCalibration(
        KiCadViewCalibration calibration,
        Rect worldBounds,
        Rect contentRect)
    {
        this.thisKiCadTraceCalibrationDragReferenceCalibration = new KiCadCalibrationValues(
            calibration.ScaleX,
            calibration.ScaleY,
            calibration.OffsetX,
            calibration.OffsetY,
            calibration.MirrorX,
            calibration.MirrorY);

        this.thisKiCadTraceCalibrationDragReferenceWorldBounds = worldBounds;
        this.thisKiCadTraceCalibrationDragReferenceContentRect = contentRect;

        this.SchematicsKiCadOverlayCanvas.OverlayTransform = Matrix.Identity;
    }

    // ###########################################################################################
    // Drops the drag-time reference and any transform applied from it. Anything that changes which
    // geometry is on screen, or that ends calibration, goes through here so a later drag can never
    // transform from a reference belonging to different geometry.
    // ###########################################################################################
    private void ClearKiCadTraceCalibrationDragTransform()
    {
        this.thisKiCadTraceCalibrationDragReferenceCalibration = null;
        this.thisKiCadTraceCalibrationDragReferenceWorldBounds = default;
        this.thisKiCadTraceCalibrationDragReferenceContentRect = default;

        this.SchematicsKiCadOverlayCanvas.OverlayTransform = Matrix.Identity;
    }

    // ###########################################################################################
    // Replaces just the calibration box/handles primitive in the already-drawn overlay, leaving
    // whichever trace/pad primitives were last rebuilt untouched. RefreshKiCadOverlayNow always
    // appends the box as the LAST primitive (calibration mode's branch), which is what makes this
    // safe - there is exactly one to replace and it is always at the end.
    // ###########################################################################################
    private void RefreshKiCadCalibrationBoxPrimitiveOnly()
    {
        var primitives = this.SchematicsKiCadOverlayCanvas.Primitives;
        var updatedPrimitives = primitives.Count > 0
            ? primitives.Take(primitives.Count - 1).ToList()
            : new List<KiCadOverlayPrimitive>();

        // Built at the box's true place and drawn untransformed (DrawnUntransformed): the traces under
        // it are moved by the transform, the box is not moved twice.
        updatedPrimitives.Add(this.BuildKiCadCalibrationBoxPrimitive());
        this.SchematicsKiCadOverlayCanvas.SetGeometry(updatedPrimitives);
    }

    // ###########################################################################################
    // Completes the active KiCad calibration drag: the box let go of, the traces drawn sharp again
    // at once - from the very geometry the drag moved, under the matrix it ended at.
    //
    // *** NO REBUILD ON THE RELEASE (2026-11-06). *** There was one, "so the primitives are built at
    // the calibration they represent" - measured on a fast PC, 58 ms on 250469's top and 252 ms on the
    // Open128's, on every release. A box only MOVED is drawn exactly as a rebuild draws it
    // (KiCadCalibrationTransform.IsTranslationOnly); a box resized or flipped is rebuilt once the
    // input has gone quiet (SettleKiCadCalibrationOverlay), so its traces' widths are a rebuild's.
    // Nothing else needs the primitives rebuilt: the next drag moves them from whatever calibration
    // they were built at, and hover hit-testing (off while aligning) keeps world geometry of its own.
    // ###########################################################################################
    private void CompleteKiCadTraceCalibrationDrag()
    {
        this.thisKiCadTraceCalibrationDragMode = LabelEditorDragMode.None;

        this.SchematicsKiCadOverlayCanvas.StopDrawingFromSnapshot();
        this.ScheduleKiCadCalibrationSettle();
    }

    // ###########################################################################################
    // Updates the cursor while KiCad trace calibration mode is active so resize handles and move
    // areas feel consistent with the component label editor interactions.
    // ###########################################################################################
    private void UpdateKiCadTraceCalibrationCursor(Point pointerInContainer)
    {
        if (!this.thisIsKiCadTraceCalibrationMode)
        {
            return;
        }

        if (this.thisKiCadTraceCalibrationDragMode != LabelEditorDragMode.None)
        {
            this.SchematicsContainer.Cursor = this.thisKiCadTraceCalibrationDragMode == LabelEditorDragMode.Move
                ? new Cursor(StandardCursorType.SizeAll)
                : new Cursor(StandardCursorType.Hand);
            return;
        }

        if (this.TryGetKiCadTraceCalibrationHandleAtContainerPoint(pointerInContainer, out _))
        {
            this.SchematicsContainer.Cursor = new Cursor(StandardCursorType.Hand);
            return;
        }

        if (this.IsPointerInsideCurrentKiCadCalibrationBounds(pointerInContainer))
        {
            this.SchematicsContainer.Cursor = new Cursor(StandardCursorType.SizeAll);
            return;
        }

        this.SchematicsContainer.Cursor = Cursor.Default;
    }
}