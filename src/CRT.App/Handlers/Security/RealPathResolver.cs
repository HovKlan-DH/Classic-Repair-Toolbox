using System;
using System.IO;
using System.Linq;

namespace CRT
{
    // ###########################################################################################
    // Resolves the REAL, symlink-free filesystem path a path string ultimately points at, so a
    // containment check ("is this inside the data root") cannot be defeated by a symlinked
    // directory sitting somewhere along the path.
    //
    // WHY THIS EXISTS. Path.GetFullPath is purely LEXICAL: it collapses "..", resolves relative
    // segments and fixes separators, but it never touches the filesystem and so never notices
    // that a directory along the way is a symlink (or, on Windows, a junction) pointing somewhere
    // else entirely. ExternalTargetLauncher's containment check - and the same shape of check on
    // the contribution webserver - both compare a Path.GetFullPath()'d string against the data
    // root with StartsWith. A symlinked directory INSIDE the root pointing OUTSIDE it therefore
    // passes that check while the file it actually opens is not inside the root at all - proven
    // against a real Windows junction (mklink /J), which .NET's own Directory.ResolveLinkTarget
    // recognizes and follows exactly like a symlink.
    //
    // This is currently UNREACHABLE in this application: nothing writes a symlink into the data
    // root (OnlineServices' sync writes plain bytes byte-for-byte, and nothing extracts an
    // archive there), so the gap costs nothing today. It exists so the boundary is still correct
    // the day something does - a future contribution feature that unpacks a zip into the data
    // root, say, would otherwise reopen exactly this hole.
    // ###########################################################################################
    public static class RealPathResolver
    {
        // More links followed along one path than this is no resolution - Linux's own limit (ELOOP).
        internal const int MostLinksFollowed = 40;

        // ###########################################################################################
        // Walks fullyQualifiedPath one directory component at a time, and at the first symlink or
        // junction follows it to its FINAL target (ResolveLinkTarget already collapses a whole chain
        // of links at one name in one call) - then STARTS THE WALK AGAIN from the root, on that target
        // with the rest of the path after it, as realpath(3) does. Walking on from the target instead
        // took a link further up the target's OWN path for a plain folder (code review, 2026-12-10,
        // Security: "x" pointing at "<root>/y/z" and "y" at a folder elsewhere read "<root>/x/file" as
        // "<root>/y/z/file", inside the root, while the file opened was elsewhere). On success
        // realPath is the symlink-free path - which for the overwhelmingly common case of nothing
        // along the path being linked is the input, unchanged.
        //
        // Returns FALSE when resolution could not be carried out at all: a blank or non-rooted
        // input, a malformed path, more links along it than MostLinksFollowed, or a failure partway
        // through the walk (permissions, a race with something deleting the path, a malformed
        // reparse point). realPath is then the plain lexically-normalized input, which is a
        // REASONABLE value but NOT a resolved one.
        //
        // WHY A BOOL RATHER THAN JUST THE STRING. The single caller resolves TWO paths and compares
        // them for containment. If one side resolves and the other silently falls back, the
        // comparison is made between a resolved and an unresolved path and reaches a verdict about
        // neither - it refused a legitimate file whenever the data root itself sat behind a link
        // and the root's own resolve happened to throw. A caller that cannot tell "nothing was
        // linked" from "I could not look" has no way to fail closed, so this reports which it was
        // and ExternalTargetLauncher refuses the open outright when resolution did not happen.
        //
        // Takes an ALREADY-ROOTED, already-Path.GetFullPath'd string. It does not itself call
        // GetFullPath, because a caller comparing two resolved paths needs both run through the
        // exact same normalization it already trusts, and doing that twice here would risk the two
        // disagreeing about it.
        //
        // Tolerates a path that does not exist (yet, or at all) and still reports success: nothing
        // that does not exist can be a symlink, so the walk stops resolving at the first missing
        // component and appends whatever remains of the input unresolved, rather than losing it.
        // ###########################################################################################
        public static bool TryResolveRealPath(string fullyQualifiedPath, out string realPath) =>
            RealPathResolver.TryResolveRealPath(fullyQualifiedPath, out realPath, RealPathResolver.MostLinksFollowed);

        // The limit given, for a test - every caller takes MostLinksFollowed.
        internal static bool TryResolveRealPath(string fullyQualifiedPath, out string realPath, int mostLinksFollowed)
        {
            realPath = fullyQualifiedPath;

            if (string.IsNullOrEmpty(fullyQualifiedPath))
            {
                return false;
            }

            string current = fullyQualifiedPath;

            try
            {
                // A walk per link followed, and the one that finds none.
                for (int walks = 0; walks <= mostLinksFollowed; walks++)
                {
                    if (!RealPathResolver.TryWalk(current, out string walked, out bool linkFollowed))
                    {
                        return false;
                    }

                    if (!linkFollowed)
                    {
                        realPath = walked;
                        return true;
                    }

                    current = walked;
                }

                // Links in a circle the platform's own checks did not catch, or simply more than a real
                // path has - either way not a path to reach a containment verdict about.
                return false;
            }
            catch
            {
                // A failure partway through resolution is not a reason to hand back a half-resolved
                // path that LOOKS fully resolved - that is worse than not resolving at all, since a
                // caller comparing it against the data root would trust it. Report the failure and
                // leave realPath as the plain lexically-normalized input.
                realPath = fullyQualifiedPath;
                return false;
            }
        }

        // ###########################################################################################
        // One walk of `path` from its root: up to and including its first link, which is followed -
        // `walked` is then the link's final target with the rest of the path after it, and
        // linkFollowed true - or to its end, or to its first part that does not exist, when `walked`
        // is the path as walked (each separator the platform's own). False for a path with no root
        // or a malformed one.
        // ###########################################################################################
        private static bool TryWalk(string path, out string walked, out bool linkFollowed)
        {
            walked = path;
            linkFollowed = false;

            string? root;
            try
            {
                root = Path.GetPathRoot(path);
            }
            catch
            {
                // A malformed path (invalid characters, etc.) - not this method's job to validate,
                // but equally not something it can claim to have resolved.
                return false;
            }

            if (string.IsNullOrEmpty(root))
            {
                // Not an absolute path. Callers are expected to have already normalized with
                // Path.GetFullPath, so this is a defensive fallback rather than the normal path.
                return false;
            }

            // Split on BOTH separators. Path.GetFullPath does not convert backslashes on Linux or
            // macOS, so a stored Windows-style path arriving here would otherwise be walked as one
            // giant component, no link along it would ever be resolved, and the containment check
            // would silently degrade to the purely lexical one this class exists to fix.
            string[] segments = path
                .Substring(root.Length)
                .Split(
                    new[] { Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar },
                    StringSplitOptions.RemoveEmptyEntries);

            string accumulated = root;

            for (int i = 0; i < segments.Length; i++)
            {
                accumulated = Path.Combine(accumulated, segments[i]);

                FileSystemInfo? linkTarget;

                if (Directory.Exists(accumulated))
                {
                    linkTarget = Directory.ResolveLinkTarget(accumulated, returnFinalTarget: true);
                }
                else if (File.Exists(accumulated))
                {
                    linkTarget = File.ResolveLinkTarget(accumulated, returnFinalTarget: true);
                }
                else
                {
                    // Nothing exists at this point in the path - not a not-yet-created
                    // intermediate directory, and not a symlink either, since neither can be
                    // true of something that is not there. Append whatever remains of the
                    // input UNRESOLVED and stop: there is nothing real left to walk.
                    walked = RealPathResolver.Joined(accumulated, segments.Skip(i + 1));
                    return true;
                }

                if (linkTarget != null)
                {
                    walked = RealPathResolver.Joined(linkTarget.FullName, segments.Skip(i + 1));
                    linkFollowed = true;
                    return true;
                }
            }

            walked = accumulated;
            return true;
        }

        // Joined rather than Path.Combine'd: Combine(params string[]) RESTARTS from the last rooted
        // element, so a single remaining segment that Path.IsPathRooted considers rooted would throw
        // the prefix away and hand back a path unrelated to the input.
        private static string Joined(string prefix, System.Collections.Generic.IEnumerable<string> rest) =>
            string.Join(Path.DirectorySeparatorChar, new[] { prefix }.Concat(rest));
    }
}
