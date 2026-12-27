using Avalonia;
using Avalonia.Controls;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // THE PANE AS "CAPTURE FROM OSCILLOSCOPE PIN-BY-PIN"'S HOST (IBaselineCaptureHost; see ComponentPane.axaml.cs for the file map): the
    // component shown, its pins and baselines in the draft - every member the pane's own (ComponentPane.BaselineRun.cs), handed on.
    // ###########################################################################################
    public partial class ComponentPane : IBaselineCaptureHost
    {
        IBaselineScope? IBaselineCaptureHost.Scope => this.Scope;

        // The draft's capturing - no collection.
        string? IBaselineCaptureHost.CollectionName => null;

        string IBaselineCaptureHost.ShownLabel => this.ShownLabel;

        string IBaselineCaptureHost.ShownTitle => this.ShownTitle;

        string IBaselineCaptureHost.ShownRegion => this.ShownRegion;

        bool IBaselineCaptureHost.BoardHasRegions => this.BoardHasRegions;

        IReadOnlyList<ComponentPaneBaselineRow> IBaselineCaptureHost.BaselineRows => this.BaselineRows;

        IEnumerable<string> IBaselineCaptureHost.ExpectedReadingChoices => this.ExpectedReadingChoices;

        bool IBaselineCaptureHost.EnterToCapture { get => this.EnterToCapture; set => this.EnterToCapture = value; }

        bool IBaselineCaptureHost.SaysPins { get => this.SaysPins; set => this.SaysPins = value; }

        bool IBaselineCaptureHost.CaptureDeep { get => this.CaptureDeep; set => this.CaptureDeep = value; }

        Func<WindowPlace?>? IBaselineCaptureHost.RunWindowPlace => this.RunWindowPlace;

        Action<WindowPlace>? IBaselineCaptureHost.RememberRunWindowPlace => this.RememberRunWindowPlace;

        Window? IBaselineCaptureHost.OwnerWindow => TopLevel.GetTopLevel(this) as Window;

        (PixelRect WorkingArea, double Scaling)? IBaselineCaptureHost.CaptureWindowScreenForTests => this.CaptureWindowScreenForTests;

        IReadOnlyList<BaselineRunPin> IBaselineCaptureHost.RunPins() => this.RunPins();

        void IBaselineCaptureHost.ShowCaseOn(PinoutDrawing drawing) => this.ShowCaseOn(drawing);

        string? IBaselineCaptureHost.ResolvePictureOf(ComponentImageEntry entry) => this.ResolvePictureOf(entry);

        void IBaselineCaptureHost.CommitBaselineEdits() => this.CommitBaselineEdits();

        Task<BaselineScopeCapture?> IBaselineCaptureHost.TakeCaptureAsync(StyledElement anchor, Action<string?> sayProblem) =>
            this.TakeCaptureAsync(anchor, sayProblem);

        Task<BaselineScopeCapture?> IBaselineCaptureHost.KeepDeepCaptureAsync(DeepTrace trace, string? direction, Action<string?> sayProblem) =>
            this.KeepDeepCaptureAsync(trace, direction, sayProblem);

        Task<string?> IBaselineCaptureHost.PutCaptureAsync(
            StyledElement anchor,
            BaselineScopeCapture capture,
            ComponentPaneBaselineRow? row,
            string pin,
            string signal,
            string machineState,
            Action<string?> sayProblem) =>
            this.PutCaptureAsync(anchor, capture, row, pin, signal, machineState, sayProblem);

        void IBaselineCaptureHost.SetThumbnailView(ComponentPaneBaselineRow row, string view, ScopeSettingsReading settings, DeepTrace? trace, Action<string?> sayProblem) =>
            this.SetThumbnailView(row, view, settings, trace);
    }
}
