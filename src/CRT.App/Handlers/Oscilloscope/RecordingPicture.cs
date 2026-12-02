using System;
using System.Runtime.InteropServices;
using Avalonia;
using Avalonia.Media.Imaging;
using Avalonia.Platform;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // A BASELINE'S PICTURE, WHICHEVER IT HAS (owner decision, 2026-12-01: "recordings downloaded -> the baseline image is drawn
    // from the recording; not downloaded -> the stored image, if any"): its recording drawn (RecordingStill) when the recording is
    // on this computer, else its image file. The one rule for the component pane, the component info window and "Capture from
    // oscilloscope pin-by-pin"; every method here may run off the UI thread.
    // ###########################################################################################
    public static class RecordingPicture
    {
        // ###########################################################################################
        // Where `entry`'s picture is: `resolve` says where a file of the board lies, null for nowhere on this computer.
        // ###########################################################################################
        public static string? PathOf(ComponentImageEntry entry, Func<string, string?> resolve)
        {
            ArgumentNullException.ThrowIfNull(entry);
            ArgumentNullException.ThrowIfNull(resolve);

            return RecordingPicture.PathOf(entry.File, entry.Recording, resolve);
        }

        public static string? PathOf(string? file, string? recording, Func<string, string?> resolve)
        {
            ArgumentNullException.ThrowIfNull(resolve);

            return (string.IsNullOrWhiteSpace(recording) ? null : resolve(recording.Trim()))
                ?? (string.IsNullOrWhiteSpace(file) ? null : resolve(file.Trim()));
        }

        // The recording at `path` drawn `width` wide - null, and why logged, for one that cannot be read.
        public static Bitmap? OfFile(string path, int width)
        {
            DeepTrace? trace = RecordingTrace.ReadFile(path, out string reason);

            if (trace is null)
            {
                Logger.Warning($"Could not read the oscilloscope recording [{path}] - [{reason}]");
                return null;
            }

            return RecordingPicture.Of(trace, width);
        }

        public static Bitmap Of(DeepTrace trace, int width)
        {
            PixelSize size = RecordingStill.SizeFor(width);
            int[] pixels = RecordingStill.Draw(trace, size);
            var picture = new WriteableBitmap(size, new Vector(96, 96), PixelFormat.Bgra8888, AlphaFormat.Opaque);

            using (ILockedFramebuffer frame = picture.Lock())
            {
                for (int row = 0; row < size.Height; row++)
                {
                    Marshal.Copy(pixels, row * size.Width, frame.Address + (row * frame.RowBytes), size.Width);
                }
            }

            return picture;
        }
    }
}
