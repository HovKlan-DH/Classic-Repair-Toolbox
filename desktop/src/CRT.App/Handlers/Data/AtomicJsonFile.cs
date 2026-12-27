using System;
using System.IO;
using System.Text;
using System.Text.Json;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // Writes a JSON file atomically: serialize to a sibling ".tmp" file, then swap it over the real
    // one, so a crash, a full disk or a killed process mid-write cannot leave a truncated,
    // unparseable file where working data used to be.
    //
    // This exists because the same dozen lines had been copied into three places (UserSettings.Save,
    // WorklogManager.SaveEntries and SaveWorkbook) - and only the first copy carried the note
    // explaining why File.Replace is used rather than File.Move, so a future fix to the swap
    // semantics would have been applied to one copy and silently missed in the others.
    // ###########################################################################################
    public static class AtomicJsonFile
    {
        // ###########################################################################################
        // Serializes value to path via a temp-file swap. Returns false (and logs) when nothing
        // reached disk, so callers can tell the user their data was not saved rather than reporting
        // a success that never happened. The temp file is cleaned up on failure.
        //
        // A failure is an ERROR (the "Something went wrong" card) - somebody's settings, worklog or
        // device not saved - unless the caller says the file needs nothing done when it is not
        // saved (`needsNothingDone`, code review 2026-11-07: a rebuildable cache, the local checksum
        // cache, held for a moment by a virus scanner, raised the card), which is a warning, only listed.
        // ###########################################################################################
        public static bool Write<T>(string path, T value, JsonSerializerOptions options, string whatFailed, bool needsNothingDone = false) =>
            AtomicJsonFile.TrySerialize(path, value, options, whatFailed, out string json, needsNothingDone) &&
            AtomicJsonFile.WriteText(path, json, whatFailed, needsNothingDone);

        // ###########################################################################################
        // `value` as the text Write would write - false, said as Write says a failure, when it cannot be serialized. The
        // settings' save serializes as they change and writes a moment later (UserSettings.Save, DeferredTextFile).
        // ###########################################################################################
        public static bool TrySerialize<T>(string path, T value, JsonSerializerOptions options, string whatFailed, out string json, bool needsNothingDone = false)
        {
            try
            {
                json = JsonSerializer.Serialize(value, options);
                return true;
            }
            catch (Exception ex)
            {
                AtomicJsonFile.SayNotSaved($"Failed to save {whatFailed}: [{path}] [{ex.Message}]", needsNothingDone);
                json = string.Empty;
                return false;
            }
        }

        // ###########################################################################################
        // The same swap for a text already made - the settings, serialized as they changed and written
        // a moment later (DeferredTextFile).
        // ###########################################################################################
        public static bool WriteText(string path, string json, string whatFailed, bool needsNothingDone = false)
        {
            if (string.IsNullOrEmpty(path))
            {
                Logger.Warning($"Failed to save {whatFailed}: no path given");
                return false;
            }

            string tempPath = path + ".tmp";

            try
            {
                // ### On the disk before the swap (code review, 2026-12-07): written by File.WriteAllText and swapped in at
                // once, a power cut in the moment after could leave the real file empty, its contents still in the disk's
                // cache. The same bytes File.WriteAllText wrote - UTF-8 with no byte order mark.
                using (var stream = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    byte[] bytes = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false).GetBytes(json);
                    stream.Write(bytes, 0, bytes.Length);
                    stream.Flush(flushToDisk: true);
                }

                // File.Replace, not File.Move: on Windows a rename-over cannot displace a file
                // that another handle (backup tool, sync client, antivirus) has open for reading,
                // while ReplaceFile swaps the names and succeeds. Move only ever runs for the
                // very first save, when no file exists yet to replace.
                if (File.Exists(path))
                    File.Replace(tempPath, path, destinationBackupFileName: null, ignoreMetadataErrors: true);
                else
                    File.Move(tempPath, path);

                return true;
            }
            catch (Exception ex)
            {
                AtomicJsonFile.SayNotSaved($"Failed to save {whatFailed}: [{path}] [{ex.Message}]", needsNothingDone);

                // Clean up the temp file if it was left behind. Best-effort: the real failure is
                // already logged above, and failing to delete a leftover temp file is not itself
                // worth surfacing - it is harmless and gets overwritten on the next save attempt.
                try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }

                return false;
            }
        }

        private static void SayNotSaved(string message, bool needsNothingDone)
        {
            if (needsNothingDone)
            {
                Logger.Warning(message);
            }
            else
            {
                Logger.Critical(message);
            }
        }
    }
}
