using Avalonia;
using CRT.Mobile.Data;

namespace CRT.Mobile.KiCad;

// ###########################################################################################
// HOW A PICTURE LINES UP WITH ITS KiCad VIEW - a board's "kiCadCalibrations" row for it, as the
// desktop CRT maps with it (KiCadFootprintMarks.WorldToImagePixel and WorldLengthOnPicture).
//
// The view's world bounds (KiCadPcb.WorldBounds, KiCadSheet.WorldBounds) run 0..1 across each
// axis, turned round when mirrored, then scaled by a share of the picture's pixels and moved by
// an offset in its pixels. No rotation, no shear. A picture with no row of its own uses no
// mirror, no offset and scale 1: the bounds stretched over the whole picture, as the desktop.
// A board's bottom side is mirrored across.
// ###########################################################################################
internal readonly record struct Calibration(double OffsetX, double OffsetY, double ScaleX, double ScaleY, bool MirrorX, bool MirrorY)
{
    public static readonly Calibration Identity = new(0, 0, 1, 1, false, false);

    // The schematic's row: named exactly, else by its trimmed name without regard to capitals.
    public static Calibration For(BoardFile board, string schematicName)
    {
        string wanted = schematicName.Trim();

        if (wanted.Length == 0)
            return Calibration.Identity;

        KiCadCalibrationRow? row =
            board.KiCadCalibrations.FirstOrDefault(c => string.Equals(c.Schematic, wanted, StringComparison.Ordinal)) ??
            board.KiCadCalibrations.FirstOrDefault(c => string.Equals(c.Schematic.Trim(), wanted, StringComparison.OrdinalIgnoreCase));

        return row is null ? Calibration.Identity : new Calibration(row.OffsetX, row.OffsetY, row.ScaleX, row.ScaleY, row.MirrorX, row.MirrorY);
    }

    public Point ToImage(Point world, Rect bounds, Size image)
    {
        if (bounds.Width <= 0 || bounds.Height <= 0)
            return default;

        double nx = (world.X - bounds.X) / bounds.Width;
        double ny = (world.Y - bounds.Y) / bounds.Height;

        if (this.MirrorX)
            nx = 1.0 - nx;

        if (this.MirrorY)
            ny = 1.0 - ny;

        return new Point(this.OffsetX + (nx * this.ScaleX * image.Width), this.OffsetY + (ny * this.ScaleY * image.Height));
    }

    // A picture pixel back to the world - where a tap lands.
    public Point ToWorld(Point pixel, Rect bounds, Size image)
    {
        double across = this.ScaleX * image.Width;
        double down = this.ScaleY * image.Height;

        if (across == 0 || down == 0)
            return default;

        double nx = (pixel.X - this.OffsetX) / across;
        double ny = (pixel.Y - this.OffsetY) / down;

        if (this.MirrorX)
            nx = 1.0 - nx;

        if (this.MirrorY)
            ny = 1.0 - ny;

        return new Point(bounds.X + (nx * bounds.Width), bounds.Y + (ny * bounds.Height));
    }

    // A world length (a track's width) in picture pixels: the mean of the two axes' scales.
    public double LengthOnImage(double length, Rect bounds, Size image)
    {
        double acrossX = (image.Width / Math.Max(0.0001, bounds.Width)) * Math.Abs(this.ScaleX);
        double acrossY = (image.Height / Math.Max(0.0001, bounds.Height)) * Math.Abs(this.ScaleY);

        return length * ((acrossX + acrossY) / 2.0);
    }
}
