using Avalonia;
using Avalonia.Controls;
using Avalonia.Media;
using Avalonia.Styling;
using System;
using System.Collections.Generic;
using System.Runtime.CompilerServices;

namespace Handlers.Theming
{
    // ###########################################################################################
    // Resolving an app resource that lives in App.axaml's ResourceDictionary.ThemeDictionaries.
    //
    // WHY THIS IS NOT A ONE-LINER, and why nothing should go back to a plain TryFindResource on a
    // control: a theme-variant-keyed resource is NOT resolved by the single-step lookup a control
    // instance offers. The lookup has to go through Application.Current with an EXPLICIT
    // ActualThemeVariant. Getting it wrong is completely silent - the caller's fallback renders and
    // nothing logs - which is exactly the shipped bug that once left the worklog bar's status dot
    // green while an entry's own pill showed the themed red.
    //
    // That two-step idiom had been copied into seven places, each carrying its own long comment
    // explaining the same thing, plus two inline copies with no fallback at all (which simply left a
    // Background unset on a miss). One implementation means the reasoning is recorded once and a
    // future copy has somewhere to be pointed at instead.
    //
    // Reads Application.Current but touches no control, so it works from a static helper and from a
    // headless test alike.
    // ###########################################################################################
    public static class ThemeResources
    {
        // ###########################################################################################
        // The resource for a key as T, or the given fallback when it is missing or of another type.
        //
        // A fallback is REQUIRED rather than optional-with-a-null-default on purpose: every caller
        // renders what comes back, and the two sites that had no fallback left a control's Background
        // unset on a miss, which is invisible until someone notices the panel is the wrong colour.
        // ###########################################################################################
        public static T Resolve<T>(string resourceKey, T fallback) =>
            Application.Current == null ? fallback : Resolve(resourceKey, fallback, Application.Current.ActualThemeVariant);

        // The same in a theme NAMED - a control's own (its ActualThemeVariant, a ThemeVariantScope's included) rather than the
        // application's of the moment (code review, 2026-12-14: TextLinkRenderer had a second copy of this look-up for it).
        public static T Resolve<T>(string resourceKey, T fallback, ThemeVariant variant)
        {
            if (Application.Current == null || string.IsNullOrWhiteSpace(resourceKey))
            {
                return fallback;
            }

            if (Application.Current.TryGetResource(resourceKey, variant, out var resource) &&
                resource is T typed)
            {
                return typed;
            }

            return fallback;
        }

        // ###########################################################################################
        // Same, but consulting a CONTROL's own resource scope first, so a resource set on that control
        // or an ancestor overrides the app-level one. The app lookup is still the fallback and still
        // does the whole job for a ThemeDictionaries key, which the control lookup alone does not.
        //
        // Three callers need this shape (Main's worklog bar, TabSchematics, the worklog entry editor)
        // and it is a real behavioural difference from Resolve, not a stylistic one - hence a second
        // method rather than folding the two together and quietly changing what three surfaces
        // resolve.
        // ###########################################################################################
        public static T ResolveForControl<T>(IResourceHost? host, string resourceKey, T fallback)
        {
            if (host != null &&
                host.TryFindResource(resourceKey, out var localResource) &&
                localResource is T localTyped)
            {
                return localTyped;
            }

            return Resolve(resourceKey, fallback);
        }

        // A themed brush, falling back to IndianRed - what every worklog colour resolver in this app
        // already falls back to when a key is somehow missing.
        public static IBrush ResolveBrush(string resourceKey) =>
            Resolve<IBrush>(resourceKey, Brushes.IndianRed);

        public static IBrush ResolveBrush(string resourceKey, IBrush fallback) =>
            Resolve(resourceKey, fallback);

        public static IBrush ResolveBrush(string resourceKey, IBrush fallback, ThemeVariant variant) =>
            Resolve(resourceKey, fallback, variant);

        // The Color behind a themed brush, for the callers that need to build their own brushes from
        // it (a badge fill plus a matching outline, say) rather than share one instance.
        public static Color ResolveColor(string resourceKey, Color fallback) =>
            Resolve<IBrush>(resourceKey, null!) is ISolidColorBrush solid ? solid.Color : fallback;

        // The same in a theme named - a drawn control's own as it draws (WorklogEntriesOverlay, ThumbnailWorklogPillsOverlay).
        public static Color ResolveColor(string resourceKey, Color fallback, ThemeVariant variant) =>
            Resolve<IBrush>(resourceKey, null!, variant) is ISolidColorBrush solid ? solid.Color : fallback;

        // ###########################################################################################
        // `property` of `target` painted with the theme's `resourceKey` - now, and again whenever the theme changes, as
        // {DynamicResource} is in markup. For a color set in CODE that the theme should decide (a message's red or green, a
        // link's blue): a fixed brush there kept one color in every theme - IndianRed, SeaGreen and SteelBlue on the
        // Maintainer tab, 4:1 or less on one ground or the other (2026-11-12, the theme color review).
        // *** LET GO OF IT WITH Unpaint, NEVER ClearValue OR AN ASSIGNMENT *** (code review, 2026-11-13, measured): in Avalonia
        // 12.1.4 neither ends a binding, so the next theme change painted it again - the Configuration tab's board ticked
        // back on turned red at the next theme switch. Painting a property again ends its earlier paint.
        // ###########################################################################################
        public static void Paint(StyledElement target, AvaloniaProperty<IBrush?> property, string resourceKey)
        {
            ThemeResources.Keep(target, property, target.Bind(property, target.GetResourceObservable(resourceKey)));
        }

        // ###########################################################################################
        // The same for a key the theme may not have - a worklog's category CRT does not know reads `fallback`, as every worklog color
        // always has. And while `target` stands in no window yet, it has the color of the theme CRT is in (Resolve) - what it was
        // given before it followed a switch (2026-12-14), so a pill read before it is shown has its color, and takes its own
        // theme's as it is shown.
        // ###########################################################################################
        public static void Paint(StyledElement target, AvaloniaProperty<IBrush?> property, string resourceKey, IBrush fallback)
        {
            ThemeResources.Keep(target, property, target.Bind(property, target.GetResourceObservable(
                resourceKey,
                found => found as IBrush ?? ThemeResources.ResolveBrush(resourceKey, fallback))));
        }

        // ###########################################################################################
        // Words on a fill of the theme's `resourceKey`, white or black by TextOn - worked out again as the theme changes, as the
        // fill is (2026-12-14: a "#N" badge kept the color of the theme it was drawn in, and its words with it). `fallback` and a
        // target in no window yet as Paint's above.
        // ###########################################################################################
        public static void PaintTextOn(StyledElement target, AvaloniaProperty<IBrush?> property, string resourceKey, Color fallback)
        {
            ThemeResources.Keep(target, property, target.Bind(property, target.GetResourceObservable(
                resourceKey,
                found => ThemeResources.TextOn(found is ISolidColorBrush solid ? solid.Color : ThemeResources.ResolveColor(resourceKey, fallback)))));
        }

        // A text in the theme's red - a refusal, a failure, something taken away: the call made in a dozen places, ONE here
        // (code review, 2026-11-13).
        public static void PaintFail(TextBlock text) => ThemeResources.Paint(text, TextBlock.ForegroundProperty, "Text_Fail_Fg");

        // The property painted by Paint or PaintWash let go of: the binding ended and the value cleared, so styles decide it.
        public static void Unpaint(StyledElement target, AvaloniaProperty<IBrush?> property)
        {
            if (ThemeResources.Painted.TryGetValue(target, out Dictionary<AvaloniaProperty, IDisposable>? ofTarget) &&
                ofTarget.Remove(property, out IDisposable? binding))
            {
                binding.Dispose();
            }

            target.ClearValue(property);
        }

        // The same, as a faint wash of the theme's color - `alpha` of it, for a ground under words in that color (the
        // MiniPro test's PASS or FAIL over its own color: a wash worked out once kept the theme it was made in while the
        // words followed - code review, 2026-11-13).
        public static void PaintWash(StyledElement target, AvaloniaProperty<IBrush?> property, string resourceKey, byte alpha)
        {
            ThemeResources.Keep(target, property, target.Bind(property, target.GetResourceObservable(
                resourceKey,
                found => found is ISolidColorBrush solid ? new SolidColorBrush(Color.FromArgb(alpha, solid.Color.R, solid.Color.G, solid.Color.B)) : null)));
        }

        // Each painted property's binding, by the element it is on - kept no longer than the element is.
        private static readonly ConditionalWeakTable<StyledElement, Dictionary<AvaloniaProperty, IDisposable>> Painted = new();

        private static void Keep(StyledElement target, AvaloniaProperty property, IDisposable binding)
        {
            Dictionary<AvaloniaProperty, IDisposable> ofTarget = ThemeResources.Painted.GetOrCreateValue(target);

            if (ofTarget.Remove(property, out IDisposable? earlier))
            {
                earlier.Dispose();
            }

            ofTarget[property] = binding;
        }

        // ###########################################################################################
        // The text that reads on a fill of `background`: white or black, whichever has the higher contrast ratio with it -
        // CRT.Data's RegionColors.ContrastText, the one rule. For words drawn on a color the theme or the user picks: a
        // worklog's category on its "#N" badge, a submission's state on its "New" badge. White on the dark theme's lighter
        // colors read at 2:1 to 3:1 (2026-11-12).
        // ###########################################################################################
        public static IBrush TextOn(Color background) =>
            Handlers.DataHandling.RegionColors.WhiteReadsBetter(Handlers.DataHandling.RegionColors.Luminance(background.R, background.G, background.B))
                ? Brushes.White
                : Brushes.Black;

        // ###########################################################################################
        // The two Font Awesome families, resolved from the same app resources the markup uses so a
        // glyph built in code is the same font as the identical glyph declared in XAML.
        //
        // Falls back to the default family, which renders a placeholder box rather than throwing.
        // Note is the one worklog category whose icon comes from the Regular weight; everything else
        // in the worklog UI is Solid.
        // ###########################################################################################
        public static FontFamily ResolveFontAwesomeSolid() =>
            Resolve("FontAwesomeSolid", FontFamily.Default);

        public static FontFamily ResolveFontAwesomeRegular() =>
            Resolve("FontAwesomeRegular", FontFamily.Default);
    }
}
