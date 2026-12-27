namespace ClassicRepairToolbox.Tests;

// Where CRT's own code is, from the repository's root, for the tests that read every file of it: the desktop
// application, the contribution service and the library the two share (2026-12-27; one src/ and one tests/ until
// then). mobile/ is not among them: the phone app has rules of its own (mobile/CLAUDE.md) and tests of its own.
internal static class SourceFolders
{
    public static readonly string[] Sources =
    [
        Path.Combine("desktop", "src"),
        Path.Combine("server", "src"),
        Path.Combine("shared", "src"),
    ];

    public static readonly string[] Tests =
    [
        Path.Combine("desktop", "tests"),
        Path.Combine("server", "tests"),
        Path.Combine("shared", "tests"),
    ];
}
