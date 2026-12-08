using System;
using System.Runtime.InteropServices;
using Avalonia;
using Avalonia.Media.Imaging;
using Avalonia.Platform;
using Handlers.DataHandling;
using SkiaSharp;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // A BASELINE'S PICTURE, WHICHEVER IT HAS (owner decision, 2026-12-01: "recordings downloaded -> the baseline image is drawn
    // from the recording; not downloaded -> the stored image, if any"): its recording drawn (RecordingStill) when the recording is
    // on this computer, else its screen in the board's deep capture screens drawn (RecordingScreens - downloaded by everybody since
    // 2026-12-08), else its image file. The one rule for the component pane, the component info window and "Capture from oscilloscope
    // pin-by-pin"; every method here may run off the UI thread.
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

            return RecordingPicture.PathOf(entry.File, entry.Recording, resolve, entry.RecordingScreen, entry.ThumbnailView);
        }

        // ###########################################################################################
        // The same of a baseline's cells: the board's deep capture screens only while they hold the screen of `recording` by `view` -
        // a view set since they were made has none there (RecordingScreens.Holds, the board's file read once while it stays as it was).
        // ###########################################################################################
        public static string? PathOf(string? file, string? recording, Func<string, string?> resolve, string? recordingScreen = null, string? view = null)
        {
            ArgumentNullException.ThrowIfNull(resolve);

            if (string.IsNullOrWhiteSpace(recording))
            {
                return string.IsNullOrWhiteSpace(file) ? null : resolve(file.Trim());
            }

            string? screens = string.IsNullOrWhiteSpace(recordingScreen) ? null : resolve(recordingScreen.Trim());

            return resolve(recording.Trim())
                ?? (screens is not null && RecordingScreens.Holds(screens, recording, view) ? screens : null)
                ?? (string.IsNullOrWhiteSpace(file) ? null : resolve(file.Trim()));
        }

        // Whether the picture at `path` is drawn (OfFile) - a recording, or a deep capture's screen in the board's file - rather than decoded.
        public static bool IsDrawn(string? path) => OscilloscopeRecording.IsRecording(path) || RecordingScreen.IsScreensFilePath(path);

        // ###########################################################################################
        // The recording at `path` drawn `width` wide by the view its baseline's row says ("" as captured) - or, `path` the board's deep
        // capture screens, the screen there of `recording` by that view - null, and why logged, for one that cannot be read.
        // ###########################################################################################
        public static Bitmap? OfFile(string path, int width, string? thumbnailView, string? recording = null)
        {
            if (RecordingScreen.IsScreensFilePath(path))
            {
                if (RecordingScreens.Find(path, recording, thumbnailView, out string why) is not { } screen)
                {
                    Logger.Warning($"Could not read the screen of a deep capture [{recording}] in [{path}] - [{why}]");
                    return null;
                }

                return RecordingPicture.Of(screen.Trace, width, screen.View);
            }

            DeepTrace? trace = RecordingTrace.ReadFile(path, out string reason);

            if (trace is null)
            {
                Logger.Warning($"Could not read the oscilloscope recording [{path}] - [{reason}]");
                return null;
            }

            return RecordingPicture.Of(trace, width, thumbnailView);
        }

        // How wide the picture of a deep capture in a collection is - sharp in a page's large view, and well within CollectionPng's limits.
        public const int FileWidth = 1200;

        // ###########################################################################################
        // The recording drawn as a PNG, as a collection keeps one (CollectionPng): opaque, and nothing in it but the picture.
        // ###########################################################################################
        public static byte[] PngOf(DeepTrace trace, string? thumbnailView)
        {
            PixelSize size = RecordingStill.SizeFor(RecordingPicture.FileWidth);
            int[] pixels = RecordingStill.Draw(trace, size, thumbnailView);

            using var bitmap = new SKBitmap(new SKImageInfo(size.Width, size.Height, SKColorType.Bgra8888, SKAlphaType.Opaque));
            Marshal.Copy(pixels, 0, bitmap.GetPixels(), pixels.Length);

            using SKImage image = SKImage.FromBitmap(bitmap);
            using SKData png = image.Encode(SKEncodedImageFormat.Png, 100);
            return png.ToArray();
        }

        public static Bitmap Of(DeepTrace trace, int width, string? thumbnailView)
        {
            PixelSize size = RecordingStill.SizeFor(width);
            int[] pixels = RecordingStill.Draw(trace, size, thumbnailView);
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
