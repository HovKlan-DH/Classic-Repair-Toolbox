using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Handlers.Theming;
using System.Reflection;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// The link a click at a point of a TextBlock would open - TextLinkRenderer's own rule (its private TryResolveUrlAt), reached by
// reflection: actually clicking a link opens the web browser through ExternalTargetLauncher, which rule 6 rules out for a test,
// so the step just before it is what a test can pin down. ONE copy for every test class reaching it (code review, 2026-12-14),
// failing in words when the method is renamed rather than with a null reference. Not in Shared/: no other project uses it.
// ###########################################################################################
internal static class LinkClicks
{
    private static readonly MethodInfo ResolveUrlAt = Private("TryResolveUrlAt");

    private static readonly MethodInfo Pressed = Private("LinkPressed");

    public static string? UrlAt(TextBlock block, Point point) =>
        (string?)ResolveUrlAt.Invoke(null, [block, point]);

    // The link a press opens - the step before the handler opens it, which asks which button went down.
    public static string? LinkPressed(TextBlock block, PointerPressedEventArgs press) =>
        (string?)Pressed.Invoke(null, [block, press]);

    private static MethodInfo Private(string name) =>
        typeof(TextLinkRenderer).GetMethod(name, BindingFlags.NonPublic | BindingFlags.Static)
        ?? throw new InvalidOperationException($"TextLinkRenderer has no private static {name} - rename it here too");
}
