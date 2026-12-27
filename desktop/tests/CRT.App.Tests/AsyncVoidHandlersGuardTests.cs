using System.Text.RegularExpressions;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// *** AN "async void" METHOD IS GUARDED AS A WHOLE (code review, 2026-10-13). ***
//
// An async void handler has no caller: an exception after its first await is rethrown on the
// dispatcher, and App's handler lets that crash go on, on purpose. A thumbnail click, a worklog
// pill or a Configuration checkbox could end CRT that way. Each one's whole body is now a try with
// a catch (Exception ...) that logs and keeps CRT running - Main.OnBoardSelectionChanged's pattern.
//
// This reads every such method in the areas that review covered and fails on one that awaits
// anywhere but inside a top-level try with a catch-all (comments and strings set aside). An
// expression-bodied one must call a method that guards itself, named below with the reason. An
// await of HandlerGuard.RunAsync - itself one try with a catch-all - counts as guarded wherever it
// stands (2026-11-25, the account window's handlers, which came from the Maintainer tab with it).
// ###########################################################################################
public sealed class AsyncVoidHandlersGuardTests
{
    private static readonly string[] Folders =
    [
        Path.Combine("Main"),
        Path.Combine("Tabs", "Schematics"),
        Path.Combine("Tabs", "Oscilloscope"),
        Path.Combine("Tabs", "Workbooks"),
        Path.Combine("Tabs", "Worklog"),
        Path.Combine("Tabs", "Overview"),
        Path.Combine("Tabs", "Resources"),
        Path.Combine("Tabs", "Configuration"),
        Path.Combine("Tabs", "Feedback"),
        Path.Combine("Tabs", "About"),

        // The contribution side and the shared controls (code review, 2026-10-13).
        Path.Combine("Tabs", "Drafts"),
        Path.Combine("Tabs", "Contribute"),
        Path.Combine("Controls"),
    ];

    // The Maintainer tab guards its handlers through HandlerGuard instead (HandlerGuardTests), and
    // Main.Maintainer.cs is its part of Main.
    private static readonly string[] FilesNotCovered =
    [
        "Main.Maintainer.cs",
    ];

    // Expression-bodied handlers, each calling a method that is itself guarded as a whole.
    private static readonly Dictionary<string, string> ExpressionBodiedAllowed = new()
    {
        ["OnInstallUpdateClick"] = "InstallPendingUpdateAsync is one try with a catch-all",
    };

    private static readonly Regex CommentOrLiteral = new(
        @"//[^\n]*|/\*.*?\*/|@""(?:""""|[^""])*""|""(?:\\.|[^""\\\n])*""|'(?:\\.|[^'\\\n])+'",
        RegexOptions.Singleline | RegexOptions.CultureInvariant);

    private static readonly Regex AsyncVoid = new(
        @"async\s+void\s+(\w+)\s*\([^)]*\)\s*(=>|\{)",
        RegexOptions.CultureInvariant);

    // ###########################################################################################
    // The async void methods in `source` that are not guarded as a whole, by name.
    // ###########################################################################################
    internal static IReadOnlyList<string> UnguardedIn(string source)
    {
        string code = CommentOrLiteral.Replace(source, match => new string(' ', match.Length));
        var unguarded = new List<string>();

        // ###########################################################################################
        // *** A CALL TO HandlerGuard.RunAsync IS GUARDED AS A WHOLE BY ITSELF *** - one try with a catch-all that logs and
        // says what failed (HandlerGuardTests). The Maintainer tab's way, which its folder is left out of this scan for, and
        // since 2026-11-25 the account window's (Main/Account/, Main.Account.cs), which came from that tab's sign-in with it.
        // Its await is set aside here, so any OTHER await in the method is still held to the rule.
        // ###########################################################################################
        string guardSetAside = GuardedAwait.Replace(code, match => new string(' ', match.Length));

        foreach (Match method in AsyncVoid.Matches(code))
        {
            string name = method.Groups[1].Value;

            if (method.Groups[2].Value == "=>")
            {
                int end = code.IndexOf(';', method.Index + method.Length);
                string expression = code[(method.Index + method.Length)..(end < 0 ? code.Length : end)];
                bool throughGuard = Regex.IsMatch(expression, @"^\s*await\s+HandlerGuard\.RunAsync\s*\(") &&
                                    !Regex.IsMatch(guardSetAside[(method.Index + method.Length)..(end < 0 ? code.Length : end)], @"\bawait\b");

                if (!throughGuard && !ExpressionBodiedAllowed.ContainsKey(name))
                    unguarded.Add(name);

                continue;
            }

            int open = method.Index + method.Length - 1;
            int close = MatchingBrace(guardSetAside, open);
            string body = guardSetAside[(open + 1)..close];

            if (Regex.IsMatch(body, @"\bawait\b") && !IsGuarded(body))
                unguarded.Add(name);
        }

        return unguarded;
    }

    private static readonly Regex GuardedAwait = new(@"\bawait\s+HandlerGuard\.RunAsync\s*\(", RegexOptions.CultureInvariant);

    // ###########################################################################################
    // Whether a method body awaits only inside top-level try blocks that catch everything. Plain
    // statements before the first await (an early "return" on a flag) may sit outside: what
    // reaches App's handler is what is thrown after an await, where the method has no caller.
    // ###########################################################################################
    private static bool IsGuarded(string body)
    {
        var outside = new System.Text.StringBuilder();
        bool sawGuardedTry = false;
        int position = 0;

        while (position < body.Length)
        {
            var nextTry = Regex.Match(body[position..], @"(?<![\w.])try\s*\{");

            if (!nextTry.Success)
            {
                outside.Append(body[position..]);
                break;
            }

            int tryStart = position + nextTry.Index;
            string before = body[position..tryStart];

            // A try nested in another block is the body's own business, not the guard.
            if (Depth(outside.ToString() + before) != 0)
            {
                outside.Append(body[position..(tryStart + nextTry.Length)]);
                position = tryStart + nextTry.Length;
                continue;
            }

            outside.Append(before);

            int tryClose = MatchingBrace(body, tryStart + nextTry.Length - 1);
            int after = tryClose + 1;
            bool catchesAll = false;

            while (true)
            {
                var clause = Regex.Match(body[after..], @"^\s*(catch|finally)\b");

                if (!clause.Success)
                    break;

                catchesAll |= clause.Groups[1].Value == "catch" &&
                              Regex.IsMatch(body[(after + clause.Length)..], @"^\s*(\{|\(\s*(System\.)?Exception\b)");

                int clauseOpen = body.IndexOf('{', after + clause.Length);
                after = MatchingBrace(body, clauseOpen) + 1;
            }

            if (!catchesAll)
                return false;

            sawGuardedTry = true;
            position = after;
        }

        return sawGuardedTry && !Regex.IsMatch(outside.ToString(), @"\bawait\b");
    }

    private static int Depth(string text) => text.Count(c => c == '{') - text.Count(c => c == '}');

    private static int MatchingBrace(string text, int open)
    {
        int depth = 0;

        for (int i = open; i < text.Length; i++)
        {
            if (text[i] == '{')
                depth++;
            else if (text[i] == '}' && --depth == 0)
                return i;
        }

        throw new InvalidOperationException("Unbalanced braces");
    }

    [Fact]
    public void Every_async_void_method_in_the_covered_areas_is_one_try_with_a_catch_all()
    {
        string app = ResolveAppFolder();

        var files = Folders
            .Select(folder => Path.Combine(app, folder))
            .Where(Directory.Exists)
            .SelectMany(folder => Directory.GetFiles(folder, "*.cs", SearchOption.AllDirectories))
            .Where(file => !FilesNotCovered.Contains(Path.GetFileName(file)))
            .ToList();

        Assert.NotEmpty(files);

        var offences = files
            .SelectMany(file => UnguardedIn(File.ReadAllText(file))
                .Select(name => $"{Path.GetRelativePath(app, file)}: {name}"))
            .ToList();

        Assert.True(offences.Count == 0,
            "An async void method must be guarded as a whole (try { ... } catch (Exception ex) { log }):" +
            Environment.NewLine + string.Join(Environment.NewLine, offences));
    }

    // ###########################################################################################
    // *** A CLICK HANDLER NEVER THROWS AWAY THE TASK IT STARTS (code review, 2026-11-02: "Add a new
    // board"). *** `_ = DoAsync()` escapes every guard above: nothing logs a failure, and the button seems
    // to do nothing. RunGuarded, or an async void handler this class's first test holds, says what failed.
    // ###########################################################################################
    private static readonly Regex ClickHandler = new(
        @"\bvoid\s+(On\w*Click)\s*\([^)]*\)\s*\{",
        RegexOptions.CultureInvariant);

    private static readonly Regex TaskThrownAway = new(
        @"(?<![\w.])_\s*=\s*(?!=)",
        RegexOptions.CultureInvariant);

    internal static IReadOnlyList<string> ClickHandlersThrowingTasksAway(string source)
    {
        string code = CommentOrLiteral.Replace(source, match => new string(' ', match.Length));

        return ClickHandler.Matches(code)
            .Where(method =>
            {
                int open = method.Index + method.Length - 1;
                return TaskThrownAway.IsMatch(code[(open + 1)..MatchingBrace(code, open)]);
            })
            .Select(method => method.Groups[1].Value)
            .ToList();
    }

    [Fact]
    public void No_click_handler_in_the_covered_areas_throws_away_the_task_it_starts()
    {
        string app = ResolveAppFolder();

        var offences = Folders
            .Select(folder => Path.Combine(app, folder))
            .Where(Directory.Exists)
            .SelectMany(folder => Directory.GetFiles(folder, "*.cs", SearchOption.AllDirectories))
            .SelectMany(file => ClickHandlersThrowingTasksAway(File.ReadAllText(file))
                .Select(name => $"{Path.GetRelativePath(app, file)}: {name}"))
            .ToList();

        Assert.True(offences.Count == 0,
            "A click handler that starts a task hands it to RunGuarded, or is a guarded async void:" +
            Environment.NewLine + string.Join(Environment.NewLine, offences));
    }

    // That scan, on small pieces of C#.
    [Theory]
    [InlineData("void OnAClick(object s) { _ = this.GoAsync(); }", true)]
    [InlineData("void OnAClick(object s) { if (x) { _ = this.GoAsync(); } }", true)]
    [InlineData("void OnAClick(object s) { this.RunGuarded(this.GoAsync, \"Go\"); }", false)]
    [InlineData("void OnAClick(object s) { // _ = this.GoAsync();\n this.Close(); }", false)]
    [InlineData("void OnAClick(object s) { x_ = 1; y._ = 2; if (a == b) { } }", false)]
    [InlineData("void Other() { _ = this.GoAsync(); }", false)]
    public void The_click_handler_scan_tells_a_task_thrown_away_from_anything_else(string source, bool throwsAway)
    {
        Assert.Equal(throwsAway, ClickHandlersThrowingTasksAway(source).Count > 0);
    }

    // The scanner itself, on small pieces of C#.
    [Theory]
    [InlineData("async void A() { try { await X(); } catch (Exception ex) { Log(ex); } }", true)]
    [InlineData("async void A() { try { await X(); } catch (OperationCanceledException) { } catch (Exception) { } finally { Y(); } }", true)]
    [InlineData("async void A() { try { await X(); } catch { } }", true)]
    [InlineData("async void A() { await X(); }", false)]
    [InlineData("async void A() { try { await X(); } catch (OperationCanceledException) { } }", false)]
    [InlineData("async void A() { try { await X(); } catch (Exception) { } await Y(); }", false)]
    [InlineData("async void A() { if (b) return; try { await X(); } catch (Exception) { } }", true)]
    [InlineData("async void A() { await Y(); try { await X(); } catch (Exception) { } }", false)]
    [InlineData("async void A() { if (b) { try { await X(); } catch (Exception) { } } }", false)]
    [InlineData("async void A() => await X();", false)]
    [InlineData("async void OnInstallUpdateClick() => await X();", true)]
    [InlineData("async void A() { // await here\n try { await X(); } catch (Exception) { Log(\"} oops {\"); } }", true)]
    // HandlerGuard.RunAsync guards itself as a whole (2026-11-25) - but only its own await.
    [InlineData("async void A() => await HandlerGuard.RunAsync(this.GoAsync, this.Show);", true)]
    [InlineData("async void A(object s, KeyEventArgs e) { if (e.Key != Key.Enter) return; e.Handled = true; await HandlerGuard.RunAsync(this.GoAsync, m => this.Say(m)); }", true)]
    [InlineData("async void A() { await HandlerGuard.RunAsync(this.GoAsync, this.Show); await Y(); }", false)]
    [InlineData("async void A() => await HandlerGuardX.RunAsync(this.GoAsync, this.Show);", false)]
    public void The_scanner_tells_a_guarded_body_from_an_unguarded_one(string source, bool guarded)
    {
        Assert.Equal(guarded, UnguardedIn(source).Count == 0);
    }

    private static string ResolveAppFolder()
    {
        string relative = Path.Combine("desktop", "src", "CRT.App");
        var directory = new DirectoryInfo(AppContext.BaseDirectory);

        while (directory is not null && !Directory.Exists(Path.Combine(directory.FullName, relative, "Main")))
            directory = directory.Parent;

        Assert.NotNull(directory);

        return Path.Combine(directory.FullName, relative);
    }
}
