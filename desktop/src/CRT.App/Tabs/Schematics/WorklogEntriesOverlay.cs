using Avalonia;
using Avalonia.Controls;
using Avalonia.Media;
using System;
using System.Collections.Generic;
using Handlers.Geometry;
using Handlers.Theming;

namespace Tabs.TabSchematics
{
    // ###########################################################################################
    // Draws every saved worklog entry's marked area for the schematic currently on screen, each in
    // its own entry's category color - unlike SchematicHighlightsOverlay/ComponentLabelEditorOverlay,
    // which both draw every rectangle in one shared color. Used by the top-bar "Show worklogs"
    // checkbox; the "#N" badge and state pill for each entry are separate controls placed on a
    // canvas by TabSchematics.Worklog.cs, the same way the single draft entry's badge is.
    //
    // AN ENTRY CARRIES ITS CATEGORY, ITS COLOR LOOKED UP AS IT IS DRAWN - in this control's own theme, and drawn again as that
    // changes (2026-12-14): a color handed over kept the theme it was looked up in, and nothing draws the overlay again for a
    // theme switch.
    // ###########################################################################################
    public sealed class WorklogEntriesOverlay : Control
    {
        public readonly record struct Entry(Rect PixelRect, string Category, int EntryId);

        public WorklogEntriesOverlay()
        {
            this.ActualThemeVariantChanged += (_, _) => this.InvalidateVisual();
        }

        // ###########################################################################################
        // The entry whose resize markers are shown, or -1 for none. Set by TabSchematics as the
        // pointer moves over a marked area; the markers are exactly the ones the component label
        // editor draws on a selected highlight, so resizing a worklog area looks and behaves the
        // same as resizing a component label.
        // ###########################################################################################
        public static readonly StyledProperty<int> HoveredEntryIdProperty =
            AvaloniaProperty.Register<WorklogEntriesOverlay, int>(nameof(HoveredEntryId), defaultValue: -1);

        public int HoveredEntryId
        {
            get => this.GetValue(HoveredEntryIdProperty);
            set => this.SetValue(HoveredEntryIdProperty, value);
        }

        private IReadOnlyList<Entry> thisEntries = Array.Empty<Entry>();

        public IReadOnlyList<Entry> Entries
        {
            get => this.thisEntries;
            set
            {
                this.thisEntries = value ?? Array.Empty<Entry>();
                this.InvalidateVisual();
            }
        }

        // ###########################################################################################
        // All three change what Render draws, so they invalidate on assignment rather than relying
        // on every call site to remember an InvalidateVisual afterwards - which is what the two
        // existing callers happened to do, leaving any future third caller with a stale overlay
        // drawn at the previous zoom's border thickness and dash spacing.
        // ###########################################################################################
        public static readonly StyledProperty<PixelSize> BitmapPixelSizeProperty =
            AvaloniaProperty.Register<WorklogEntriesOverlay, PixelSize>(
                nameof(BitmapPixelSize), defaultValue: new PixelSize(0, 0));

        public static readonly StyledProperty<Matrix> ViewMatrixProperty =
            AvaloniaProperty.Register<WorklogEntriesOverlay, Matrix>(
                nameof(ViewMatrix), defaultValue: Matrix.Identity);

        public static readonly StyledProperty<double> FillOpacityProperty =
            AvaloniaProperty.Register<WorklogEntriesOverlay, double>(
                nameof(FillOpacity), defaultValue: 0.12);

        static WorklogEntriesOverlay()
        {
            AffectsRender<WorklogEntriesOverlay>(
                BitmapPixelSizeProperty, ViewMatrixProperty, FillOpacityProperty, HoveredEntryIdProperty);
        }

        public PixelSize BitmapPixelSize
        {
            get => this.GetValue(BitmapPixelSizeProperty);
            set => this.SetValue(BitmapPixelSizeProperty, value);
        }

        public Matrix ViewMatrix
        {
            get => this.GetValue(ViewMatrixProperty);
            set => this.SetValue(ViewMatrixProperty, value);
        }

        public double FillOpacity
        {
            get => this.GetValue(FillOpacityProperty);
            set => this.SetValue(FillOpacityProperty, value);
        }

        // The room round the image as the tab fits it (ImageFrameGeometry) - the image stands inside it.
        public Thickness ContentFrame
        {
            get => this.thisContentFrame;
            set
            {
                this.thisContentFrame = value;
                this.InvalidateVisual();
            }
        }

        private Thickness thisContentFrame;

        // ###########################################################################################
        // Forces a re-render whenever the control is re-arranged (e.g. after a splitter drag),
        // ensuring the marked areas are redrawn with up-to-date bounds.
        // ###########################################################################################
        protected override Size ArrangeOverride(Size finalSize)
        {
            var result = base.ArrangeOverride(finalSize);
            this.InvalidateVisual();
            return result;
        }

        public override void Render(DrawingContext context)
        {
            base.Render(context);

            if (this.thisEntries.Count == 0)
                return;

            if (this.Bounds.Width <= 0 || this.Bounds.Height <= 0)
                return;

            if (this.BitmapPixelSize.Width <= 0 || this.BitmapPixelSize.Height <= 0)
                return;

            var contentRect = RectGeometry.GetImageContentRect(this.Bounds.Size, this.BitmapPixelSize, this.ContentFrame);
            if (contentRect.Width <= 0 || contentRect.Height <= 0)
                return;

            double scale = Math.Max(0.0001, this.ViewMatrix.M11);
            double borderThickness = Math.Clamp(1.0 / scale, 0.5, 1.0);
            double fillOpacity = Math.Clamp(this.FillOpacity, 0.0, 1.0);
            var dashStyle = new DashStyle(new[] { Math.Clamp(6.0 / scale, 2.0, 6.0), Math.Clamp(4.0 / scale, 2.0, 4.0) }, 0);

            foreach (var entry in this.thisEntries)
            {
                var localRect = RectGeometry.PixelToLocalRect(entry.PixelRect, contentRect, this.BitmapPixelSize);
                var borderRect = RectGeometry.InsetRectForStroke(localRect, borderThickness);

                Color color = this.ColorOf(entry);
                var fillBrush = new SolidColorBrush(color, fillOpacity);
                var pen = new Pen(new SolidColorBrush(color, 1.0), borderThickness, dashStyle);

                context.DrawRectangle(fillBrush, null, localRect);
                context.DrawRectangle(null, pen, borderRect);

                if (entry.EntryId >= 0 && entry.EntryId == this.HoveredEntryId)
                {
                    DrawResizeMarkers(context, borderRect, scale, color);
                }
            }
        }

        // An entry's color as this control draws it - its category's, in its own theme.
        internal Color ColorOf(Entry entry) => WorklogInfoPillBuilder.CategoryColorIn(entry.Category, this.ActualThemeVariant);

        // ###########################################################################################
        // Draws compact square marker segments at the 4 corners and 4 side centres of the hovered
        // area, matching ComponentLabelEditorOverlay.DrawSelectionMarkers so the two editors present
        // the same affordance. On a small area the side markers shrink or vanish rather than
        // overlapping the corners, which would imply a resize direction the handle does not offer.
        //
        // Sized in screen terms (divided by scale) so the markers stay a constant size on screen at
        // any zoom, exactly as the hit rectangles in LabelEditorGeometry are.
        // ###########################################################################################
        // Draws the resize affordance on the hovered area, in the entry's own category colour.
        //
        // The marker layout comes from SelectionMarkerGeometry, shared with the component label
        // editor's selected highlight - the two are meant to look identical, and sharing the maths
        // is what makes that true rather than a comment claiming it.
        // ###########################################################################################
        private static void DrawResizeMarkers(DrawingContext context, Rect rect, double scale, Color color)
        {
            var markerBrush = new SolidColorBrush(color, 1.0);

            foreach (var markerRect in SelectionMarkerGeometry.BuildSelectionMarkerRects(rect, scale))
            {
                context.DrawRectangle(markerBrush, null, markerRect);
            }
        }
    }
}
