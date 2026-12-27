using System.Reflection;
using CRT;
using Handlers.DataHandling;
using Handlers.OnlineHandling;

namespace ClassicRepairToolbox.Tests;

// Characterisation tests for the manifest-validation predicates inside OnlineServices - the
// checks every entry of the online checksum manifest must pass before the sync writes a single
// byte to disk.
//
// This is a trust boundary, not a parser. The manifest is fetched over the network, and its
// entries decide WHERE a file is written and WHERE it is downloaded from: a hole in
// TryResolveValidatedLocalPath is a write outside the data root, and a hole in
// TryCreateTrustedDownloadUri is a download from somebody else's server. That puts these in the
// same category as ExternalTargetLauncher, and they are tested here for the same reason.
//
// IMPORTANT - why this file uses reflection:
// CLAUDE.md rules OnlineServices out of scope as an I/O boundary class, and that is right for
// FetchManifestAsync / SyncFilesAsync / DownloadFileAsync - those need a real server. The four
// predicates covered here are not I/O; they are string, Uri and Path logic that happens to live
// in that class, and they run BEFORE any file is touched. They are private, so - exactly as in
// ExternalTargetLauncherTests - they are reached by reflection rather than by making a real sync
// testable. If these lookups ever fail, the fix is to make the predicates `internal` (the app
// project already grants InternalsVisibleTo to this project), not to drive a sync.
//
// Nothing here touches the filesystem: the predicates resolve path STRINGS only, so the data root
// below is a synthetic absolute path that is never created. That is part of what is being pinned
// down - containment must not depend on the file already existing.
//
// TryCreateTrustedDownloadUri reads AppConfig.GetChecksumsUrl(), which reads
// UserSettings.DownloadDataFromTestSource, so this class joins the "UserSettings" collection per
// the CLAUDE.md rule about test classes that touch that static.
[Collection("UserSettings")]
public class OnlineServicesTests : IDisposable
{
    // Every test starts with nothing the check-in remembers for the run (code review loop, 2026-12-12, round 3): xunit makes the
    // class anew for each test, and a day an earlier test left in OnlineServices' statics - the day a failure was said, or a day
    // number not kept - changed what the next check-in test in the random order logged and sent.
    //
    // And checks in as a release does, to the live service, whatever this build's version is (2026-12-14): an alpha or a beta
    // keeps its check-in under names of its own, and the tests below read and write the settings file's names.
    public OnlineServicesTests()
    {
        OnlineServices.ForgetCheckInRunStateForTests();
        UserSettings.CheckInsGoToTestServerForTests = false;
    }

    public void Dispose()
    {
        UserSettings.CheckInsGoToTestServerForTests = null;
        GC.SuppressFinalize(this);
    }

    // Never created on disk - see the header. GetFullPath normalises it for the current platform
    // so the same assertions hold on Windows and on the Linux CI runner.
    private static readonly string DataRoot =
        Path.GetFullPath(Path.Combine(Path.GetTempPath(), "crt-online-tests-root"));

    // 64 hex characters - the shape SHA-256 hex is required to have.
    private const string ValidChecksum =
        "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef";

    // Read from configuration rather than hardcoded, so that changing the domain does not quietly
    // turn every "trusted host" assertion below into a test of a string that no longer matters.
    private static string TrustedAuthority =>
        new Uri(AppConfig.GetChecksumsUrl(), UriKind.Absolute).Authority;

    // ------------------------------------------------------------- private predicates

    private static MethodInfo GetPrivateMethod(string name)
    {
        MethodInfo? method = typeof(OnlineServices)
            .GetMethod(name, BindingFlags.NonPublic | BindingFlags.Static);

        Assert.True(method is not null,
            $"OnlineServices.{name} not found - if it was renamed, update these tests.");

        return method!;
    }

    private static bool TryResolveValidatedLocalPath(
        string? dataRoot, string? manifestFile, out string localPath, out string failureReason)
    {
        object?[] args = { dataRoot, manifestFile, null, null };
        bool result = (bool)GetPrivateMethod("TryResolveValidatedLocalPath").Invoke(null, args)!;
        localPath = (string)(args[2] ?? string.Empty);
        failureReason = (string)(args[3] ?? string.Empty);
        return result;
    }

    private static bool TryNormalizeManifestChecksum(string? checksum, out string normalizedChecksum)
    {
        object?[] args = { checksum, null };
        bool result = (bool)GetPrivateMethod("TryNormalizeManifestChecksum").Invoke(null, args)!;
        normalizedChecksum = (string)(args[1] ?? string.Empty);
        return result;
    }

    private static bool TryCreateTrustedDownloadUri(
        string? url, out Uri? downloadUri, out string failureReason)
    {
        object?[] args = { url, null, null };
        bool result = (bool)GetPrivateMethod("TryCreateTrustedDownloadUri").Invoke(null, args)!;
        downloadUri = args[1] as Uri;
        failureReason = (string)(args[2] ?? string.Empty);
        return result;
    }

    private static bool TryValidateManifestEntry(
        DataFileEntry entry,
        string dataRoot,
        out string localPath,
        out Uri? downloadUri,
        out string expectedChecksum,
        out string failureReason)
    {
        object?[] args = { entry, dataRoot, null, null, null, null };
        bool result = (bool)GetPrivateMethod("TryValidateManifestEntry").Invoke(null, args)!;
        localPath = (string)(args[2] ?? string.Empty);
        downloadUri = args[3] as Uri;
        expectedChecksum = (string)(args[4] ?? string.Empty);
        failureReason = (string)(args[5] ?? string.Empty);
        return result;
    }

    // --------------------------------------------- local path: what is allowed inside

    [Fact]
    public void A_relative_manifest_path_resolves_inside_the_data_root()
    {
        // The manifest is generated server-side and always uses forward slashes, so the separator
        // conversion is not cosmetic - without it nothing would resolve on Windows.
        Assert.True(TryResolveValidatedLocalPath(
            DataRoot, "Commodore/C64/250407/250407.xlsx", out string localPath, out string failureReason));

        Assert.Equal(Path.Combine(DataRoot, "Commodore", "C64", "250407", "250407.xlsx"), localPath);
        Assert.Empty(failureReason);
    }

    [Fact]
    public void Traversal_that_stays_inside_the_data_root_is_allowed()
    {
        // ".." is not banned outright - only escaping is. A generated path that doubles back is
        // odd rather than hostile, and it still lands somewhere legitimate.
        Assert.True(TryResolveValidatedLocalPath(
            DataRoot, "Commodore/../Amstrad/CPC464/board.xlsx", out string localPath, out _));

        Assert.Equal(Path.Combine(DataRoot, "Amstrad", "CPC464", "board.xlsx"), localPath);
    }

    [Fact]
    public void Surrounding_whitespace_in_a_manifest_path_is_trimmed()
    {
        Assert.True(TryResolveValidatedLocalPath(
            DataRoot, "  Commodore/C64/notes.txt  ", out string localPath, out _));

        Assert.Equal(Path.Combine(DataRoot, "Commodore", "C64", "notes.txt"), localPath);
    }

    [Fact]
    public void Validation_does_not_require_the_file_to_exist()
    {
        // Phase 1 of SyncFilesAsync validates every entry before it looks at the disk at all, and
        // the common case is a file that is not there yet. A containment check that only worked
        // for existing files would pass in testing and wave new downloads through in the field.
        Assert.False(Directory.Exists(DataRoot));

        Assert.True(TryResolveValidatedLocalPath(
            DataRoot, "Commodore/C64/never-downloaded.xlsx", out _, out _));
    }

    // ---------------------------------------------- local path: what must be rejected

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void An_empty_data_root_is_rejected(string? dataRoot)
    {
        Assert.False(TryResolveValidatedLocalPath(dataRoot, "file.xlsx", out _, out string failureReason));
        Assert.Equal("data root is empty", failureReason);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void An_empty_manifest_path_is_rejected(string? manifestFile)
    {
        // What a manifest entry missing its "file" key deserialises to.
        Assert.False(TryResolveValidatedLocalPath(DataRoot, manifestFile, out _, out string failureReason));
        Assert.Equal("manifest file path is empty", failureReason);
    }

    [Theory]
    [InlineData("/etc/passwd")]
    [InlineData("/")]
    [InlineData("  /var/tmp/evil.so  ")]
    public void An_absolute_manifest_path_is_rejected(string manifestFile)
    {
        // The manifest may only ever name a path RELATIVE to the data root. An absolute one would
        // make Path.Combine discard the root entirely and write wherever the server said.
        Assert.False(TryResolveValidatedLocalPath(DataRoot, manifestFile, out _, out string failureReason));
        Assert.Equal("manifest file path must be relative", failureReason);
    }

    [Fact]
    public void Drive_qualified_and_unc_manifest_paths_are_rejected_on_windows()
    {
        // Path.IsPathRooted is platform-dependent, so this rule is asserted where it applies
        // rather than pretended to be cross-platform: on Linux "C:\Windows\evil.dll" contains no
        // separator at all and is simply a very odd FILE NAME sitting inside the data root.
        if (!OperatingSystem.IsWindows())
            return;

        // windows-path-literal: a hostile input, in a test that returns early off Windows.
        Assert.False(TryResolveValidatedLocalPath(
            DataRoot, @"C:\Windows\Board32\evil.dll", out _, out string driveFailure));
        Assert.Equal("manifest file path must be relative", driveFailure);

        Assert.False(TryResolveValidatedLocalPath(
            DataRoot, @"\\attacker\share\evil.dll", out _, out string uncFailure));
        Assert.Equal("manifest file path must be relative", uncFailure);
    }

    [Theory]
    [InlineData("../outside.xlsx")]
    [InlineData("Commodore/../../outside.xlsx")]
    [InlineData("Commodore/C64/../../../../../../etc/passwd")]
    public void A_manifest_path_that_escapes_the_data_root_is_rejected(string manifestFile)
    {
        Assert.False(TryResolveValidatedLocalPath(DataRoot, manifestFile, out _, out string failureReason));
        Assert.Equal("manifest file path escapes data root", failureReason);
    }

    [Fact]
    public void A_sibling_directory_whose_name_merely_starts_with_the_data_root_is_rejected()
    {
        // This is why the comparison is against the data root WITH a trailing separator appended.
        // "<root>-evil/x" starts with "<root>" as a plain string, so a naive StartsWith check
        // would happily accept a write into the directory next door.
        string escape = "../" + Path.GetFileName(DataRoot) + "-evil/x.xlsx";

        Assert.False(TryResolveValidatedLocalPath(DataRoot, escape, out _, out string failureReason));
        Assert.Equal("manifest file path escapes data root", failureReason);
    }

    [Theory]
    [InlineData(".")]
    [InlineData("Commodore/..")]
    public void A_manifest_path_that_resolves_to_the_data_root_itself_is_rejected(string manifestFile)
    {
        // Contained, but not a file - it would have the sync try to overwrite the data root
        // directory with a download, which is why it gets its own check and its own message.
        Assert.False(TryResolveValidatedLocalPath(DataRoot, manifestFile, out _, out string failureReason));
        Assert.Equal("manifest file path resolves to the data root", failureReason);
    }

    [Fact]
    public void A_manifest_path_that_cannot_be_resolved_is_reported_rather_than_thrown()
    {
        // An embedded null makes Path.GetFullPath throw. The manifest is remote input, so one
        // malformed entry has to be skipped and logged - never take the whole sync down with it.
        Assert.False(TryResolveValidatedLocalPath(
            DataRoot, "Commodore/ba\0d.xlsx", out _, out string failureReason));

        Assert.StartsWith("manifest file path is invalid:", failureReason);
    }

    // ------------------------------------------------------------------------ checksum

    [Fact]
    public void A_well_formed_checksum_is_accepted_trimmed_and_lowercased()
    {
        // Downloaded bytes are hashed with Convert.ToHexString(...).ToLowerInvariant(), and the
        // two are then compared with StringComparison.Ordinal - so normalising here is what stops
        // an uppercase manifest checksum failing every single verification.
        Assert.True(TryNormalizeManifestChecksum(
            "  " + ValidChecksum.ToUpperInvariant() + "  ", out string normalized));

        Assert.Equal(ValidChecksum, normalized);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void A_missing_checksum_is_rejected(string? checksum)
    {
        Assert.False(TryNormalizeManifestChecksum(checksum, out _));
    }

    [Theory]
    // 63 characters - one short.
    [InlineData("0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcde")]
    // 65 characters - one long.
    [InlineData("0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef0")]
    // Right length, but 'g' is not hex.
    [InlineData("g123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef")]
    // Right length, but a separator has crept in.
    [InlineData("0123456789abcdef-123456789abcdef0123456789abcdef0123456789abcdef")]
    public void A_checksum_of_the_wrong_length_or_alphabet_is_rejected(string checksum)
    {
        Assert.False(TryNormalizeManifestChecksum(checksum, out _));
    }

    [Fact]
    public void A_rejected_checksum_leaves_the_normalised_value_empty()
    {
        // The caller passes this straight on to the download verification, so it must not be left
        // holding a half-normalised value from a failed parse.
        Assert.False(TryNormalizeManifestChecksum("not-a-checksum", out string normalized));
        Assert.Empty(normalized);
    }

    // --------------------------------------------------------------------- download URL

    [Fact]
    public void A_download_url_on_the_configured_authority_is_accepted()
    {
        Assert.True(TryCreateTrustedDownloadUri(
            $"https://{TrustedAuthority}/app-data/Commodore/C64/250407.xlsx",
            out Uri? downloadUri,
            out string failureReason));

        Assert.NotNull(downloadUri);
        Assert.Equal(TrustedAuthority, downloadUri!.Authority);
        Assert.Empty(failureReason);
    }

    [Fact]
    public void The_scheme_and_host_are_matched_case_insensitively_after_trimming()
    {
        Assert.True(TryCreateTrustedDownloadUri(
            $"  HTTPS://{TrustedAuthority.ToUpperInvariant()}/app-data/x.xlsx  ", out Uri? downloadUri, out _));

        Assert.NotNull(downloadUri);
    }

    [Fact]
    public void An_explicit_default_https_port_is_accepted_because_Uri_elides_it()
    {
        // Characterisation, not a rule anybody wrote: Uri.Authority drops :443 for https, so an
        // explicitly-defaulted port still compares equal to the trusted authority.
        Assert.True(TryCreateTrustedDownloadUri(
            $"https://{TrustedAuthority}:443/app-data/x.xlsx", out _, out _));
    }

    [Fact]
    public void A_non_default_port_on_the_trusted_host_is_rejected()
    {
        // The other half of the above: :8443 survives into Authority and therefore does not match.
        Assert.False(TryCreateTrustedDownloadUri(
            $"https://{TrustedAuthority}:8443/app-data/x.xlsx", out Uri? downloadUri, out string failureReason));

        Assert.Null(downloadUri);
        Assert.Contains("is not trusted", failureReason);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void An_empty_download_url_is_rejected(string? url)
    {
        Assert.False(TryCreateTrustedDownloadUri(url, out _, out string failureReason));
        Assert.Equal("download URL is empty", failureReason);
    }

    [Theory]
    [InlineData("app-data/Commodore/C64/250407.xlsx")]
    [InlineData("not a url at all")]
    public void A_download_url_that_is_not_absolute_is_rejected(string url)
    {
        Assert.False(TryCreateTrustedDownloadUri(url, out _, out string failureReason));
        Assert.Equal("download URL is not a valid absolute URI", failureReason);
    }

    [Theory]
    // Protocol-relative - a browser would resolve it, but it carries no authority to check.
    [InlineData("//classic-repair-toolbox.dk/app-data/x.xlsx")]
    // A bare local path, which is what a manifest generator bug would most plausibly emit.
    [InlineData("/etc/passwd")]
    public void A_slash_prefixed_download_url_is_rejected_whichever_way_Uri_reads_it(string url)
    {
        // Deliberately asserts the OUTCOME and not the failure reason: Uri's implicit-file-path
        // handling is platform-dependent, so "//host/share" parses on Windows as an absolute UNC
        // file:// URI (rejected a check later, for not being HTTPS) while elsewhere it may not
        // parse as absolute at all (rejected immediately). Either route is correct and the message
        // differs, so pinning one of them here would just be a test that fails on the Linux CI
        // runner or on the project owner's machine depending on who wrote it. What must hold on every
        // platform is that nothing slash-prefixed ever becomes a download URI.
        Assert.False(TryCreateTrustedDownloadUri(url, out Uri? downloadUri, out _));
        Assert.Null(downloadUri);
    }

    [Theory]
    [InlineData("http")]
    [InlineData("ftp")]
    [InlineData("file")]
    public void A_download_url_that_is_not_https_is_rejected(string scheme)
    {
        // Checked before the authority, so plain http to the RIGHT host is still refused: the
        // checksum verification that follows cannot tell a tampered download from a real one.
        Assert.False(TryCreateTrustedDownloadUri(
            $"{scheme}://{TrustedAuthority}/app-data/x.xlsx", out _, out string failureReason));

        Assert.Equal("download URL must use HTTPS", failureReason);
    }

    [Fact]
    public void A_download_url_on_another_host_is_rejected_and_the_reason_names_it()
    {
        Assert.False(TryCreateTrustedDownloadUri(
            "https://evil.example/app-data/x.xlsx", out Uri? downloadUri, out string failureReason));

        Assert.Null(downloadUri);
        Assert.Contains("evil.example", failureReason);
    }

    [Fact]
    public void A_host_that_only_looks_like_the_trusted_one_is_rejected()
    {
        // The three shapes a sloppier check would let through: the trusted name as a subdomain of
        // somebody else's domain, an extra label bolted onto the front of it, and the trusted name
        // pushed into the userinfo so that the URL merely READS like the right host. Uri.Authority
        // excludes userinfo, which is what makes the third one fail.
        Assert.False(TryCreateTrustedDownloadUri($"https://{TrustedAuthority}.evil.example/x.xlsx", out _, out _));
        Assert.False(TryCreateTrustedDownloadUri($"https://cdn.{TrustedAuthority}/x.xlsx", out _, out _));
        Assert.False(TryCreateTrustedDownloadUri($"https://{TrustedAuthority}@evil.example/x.xlsx", out _, out _));
    }

    [Fact]
    public void Switching_to_the_beta_data_source_cannot_widen_what_is_trusted()
    {
        // GetChecksumsUrl() returns the BETA manifest when UserSettings.DownloadDataFromTestSource
        // is on, and TryCreateTrustedDownloadUri derives the trusted authority from whichever URL
        // it returns. Both are on the same host today, so that setting changes the PATH the
        // manifest is read from and nothing about which server downloads may come from. If that
        // ever stops being true the beta switch becomes a trust decision, and this is the test
        // that will say so.
        Assert.Equal(
            new Uri(AppConfig.ChecksumsUrl, UriKind.Absolute).Authority,
            new Uri(AppConfig.ChecksumsUrl_test, UriKind.Absolute).Authority);
    }

    // The trusted authority is MEMOISED against the URL it came from, not computed once for the
    // life of the process. It used to be a static readonly filled in by the type initializer, which
    // is wrong now that GetChecksumsUrl() reads a user setting: whichever source happened to be
    // selected the first time this class was touched would be frozen in for the whole session.
    //
    // Both sources are on the same host today, so this cannot assert two DIFFERENT authorities - it
    // asserts the thing that would actually break, which is that toggling the setting either way
    // still validates against the authority the currently-configured manifest names. A frozen value
    // passes this only while the two hosts agree; the test above is what fails when they stop.
    [Fact]
    public void The_trusted_authority_is_re_derived_when_the_data_source_setting_changes()
    {
        bool originalSetting = UserSettings.DownloadDataFromTestSource;

        try
        {
            foreach (bool useTestSource in new[] { false, true, false })
            {
                UserSettings.DownloadDataFromTestSource = useTestSource;

                string expectedAuthority =
                    new Uri(AppConfig.GetChecksumsUrl(), UriKind.Absolute).Authority;

                Assert.True(TryCreateTrustedDownloadUri(
                    $"https://{expectedAuthority}/app-data/x.xlsx", out Uri? uri, out string reason));

                Assert.Equal(string.Empty, reason);
                Assert.Equal(expectedAuthority, uri!.Authority);

                // The memo must not have widened what is accepted: an unrelated host is still
                // refused after the switch, which is the failure mode a stale cache would cause if
                // the two sources ever moved apart.
                Assert.False(TryCreateTrustedDownloadUri(
                    "https://evil.example/app-data/x.xlsx", out _, out _));
            }
        }
        finally
        {
            UserSettings.DownloadDataFromTestSource = originalSetting;
        }
    }

    // Repeated validation of the same source is the hot path - a sync validates one manifest entry
    // per file, thousands of them - and it must keep returning the same answer while the memo is
    // being reused, not just on the first call that fills it.
    [Fact]
    public void Repeated_validation_against_the_same_source_stays_consistent()
    {
        string authority = TrustedAuthority;

        for (int i = 0; i < 50; i++)
        {
            Assert.True(TryCreateTrustedDownloadUri($"https://{authority}/app-data/{i}.xlsx", out Uri? uri, out _));
            Assert.Equal(authority, uri!.Authority);
            Assert.False(TryCreateTrustedDownloadUri($"https://other.example/app-data/{i}.xlsx", out _, out _));
        }
    }

    // ------------------------------------------------------- the whole entry, in order

    [Fact]
    public void A_valid_entry_yields_a_local_path_a_download_uri_and_a_lowercased_checksum()
    {
        DataFileEntry entry = new()
        {
            File = "Commodore/C64/250407/250407.xlsx",
            Checksum = ValidChecksum.ToUpperInvariant(),
            Url = $"https://{TrustedAuthority}/app-data/Commodore/C64/250407/250407.xlsx",
        };

        Assert.True(TryValidateManifestEntry(
            entry, DataRoot, out string localPath, out Uri? downloadUri, out string expectedChecksum, out string failureReason));

        Assert.Equal(Path.Combine(DataRoot, "Commodore", "C64", "250407", "250407.xlsx"), localPath);
        Assert.NotNull(downloadUri);
        Assert.Equal(ValidChecksum, expectedChecksum);
        Assert.Empty(failureReason);
    }

    [Fact]
    public void The_path_check_runs_before_the_checksum_and_url_checks()
    {
        // Order decides what gets logged. An entry that is wrong in three ways should be reported
        // as the containment failure, because that is the one worth somebody noticing.
        DataFileEntry entry = new()
        {
            File = "../outside.xlsx",
            Checksum = "nonsense",
            Url = "http://evil.example/x.xlsx",
        };

        Assert.False(TryValidateManifestEntry(entry, DataRoot, out _, out _, out _, out string failureReason));
        Assert.Equal("manifest file path escapes data root", failureReason);
    }

    [Fact]
    public void The_checksum_check_runs_before_the_url_check()
    {
        DataFileEntry entry = new()
        {
            File = "Commodore/C64/250407/250407.xlsx",
            Checksum = "nonsense",
            Url = "http://evil.example/x.xlsx",
        };

        Assert.False(TryValidateManifestEntry(entry, DataRoot, out _, out _, out _, out string failureReason));
        Assert.Equal("manifest checksum is missing or invalid", failureReason);
    }

    [Fact]
    public void An_entry_whose_only_fault_is_an_untrusted_url_is_still_rejected()
    {
        // A correct path and a correct checksum do not buy an entry a download from anywhere else.
        DataFileEntry entry = new()
        {
            File = "Commodore/C64/250407/250407.xlsx",
            Checksum = ValidChecksum,
            Url = "https://evil.example/app-data/250407.xlsx",
        };

        Assert.False(TryValidateManifestEntry(
            entry, DataRoot, out _, out Uri? downloadUri, out _, out string failureReason));

        Assert.Null(downloadUri);
        Assert.Contains("evil.example", failureReason);
    }

    [Fact]
    public void An_entry_with_every_field_defaulted_is_rejected()
    {
        // DataFileEntry's properties all default to string.Empty, which is what an entry missing
        // its keys deserialises to. It must not sail through as "the data root".
        Assert.False(TryValidateManifestEntry(
            new DataFileEntry(), DataRoot, out _, out _, out _, out string failureReason));

        Assert.Equal("manifest file path is empty", failureReason);
    }

    // ###########################################################################################
    // THE LAUNCH CHECK-IN ONLY WHILE "Send anonymous usage statistics" IS CHECKED (owner request, 2026-12-12: an opt-out, "like I
    // need to do for the iPhone app"). The sending is handed in - no network (rule 6): unchecked, nothing is handed to it;
    // checked, the form CRT has always sent, once.
    // ###########################################################################################
    [Fact]
    public async Task The_launch_check_in_is_sent_only_while_usage_statistics_are_checked()
    {
        using var workspace = new TempWorkspace();
        var sent = new List<Dictionary<string, string>>();

        async Task<int> Post(FormUrlEncodedContent form)
        {
            string body = await form.ReadAsStringAsync();
            sent.Add(body.Split('&').Select(pair => pair.Split('=')).ToDictionary(pair => Uri.UnescapeDataString(pair[0]), pair => Uri.UnescapeDataString(pair[1].Replace('+', ' '))));
            return 200;
        }

        try
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));

            UserSettings.SendUsageStatistics = false;
            Assert.False(await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon));
            Assert.Empty(sent);

            UserSettings.SendUsageStatistics = true;
            Assert.True(await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon));

            Dictionary<string, string> form = Assert.Single(sent);
            Assert.Equal(CheckInContract.ControlValue, form[CheckInContract.ControlField]);
            Assert.Equal(OnlineServices.DescribeMachine().OsHighLevel, form[CheckInContract.OsHighlevelField]);
        }
        finally
        {
            // An empty file, never a missing one: LoadFrom keeps the settings in memory when there is no file.
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    private static readonly DateTimeOffset Noon = new(2026, 12, 12, 12, 0, 0, TimeSpan.Zero);

    // ###########################################################################################
    // AT MOST ONCE A DAY (owner decision, 2026-12-12: option C - the service stores no address, so one check-in a day is what lets
    // a day's check-ins count the installations in use). The day is the server's, Danish time (CheckInContract.DayOf), kept only
    // once the service ANSWERED: another
    // launch that day sends nothing, the next day sends again, and the day survives CRT closing (it is a setting).
    // ###########################################################################################
    [Fact]
    public async Task The_check_in_is_sent_once_a_day_and_again_the_next_day()
    {
        using var workspace = new TempWorkspace();
        int sent = 0;

        Task<int> Post(FormUrlEncodedContent form)
        {
            sent++;
            return Task.FromResult(200);
        }

        try
        {
            string settings = workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}");
            UserSettings.LoadFrom(settings);

            Assert.True(await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon));
            Assert.Equal("2026-12-12", UserSettings.LastCheckInDay);

            // Later the same day in Denmark, 23:59 there (22:59 UTC) - and after a restart, the settings read again from the file.
            UserSettings.Flush();
            UserSettings.LoadFrom(settings);
            Assert.False(await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon.AddHours(10).AddMinutes(59)));
            Assert.Equal(1, sent);

            // Past midnight in Denmark (23:00 UTC) it is another day.
            Assert.True(await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon.AddHours(11)));
            Assert.Equal(2, sent);
            Assert.Equal("2026-12-13", UserSettings.LastCheckInDay);
        }
        finally
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // ###########################################################################################
    // *** A PRE-RELEASE'S CHECK-IN AND A RELEASE'S ARE REMEMBERED APART (owner decision, 2026-12-14). *** An alpha or a beta checks
    // in to the test instance, a release to the live service, and one settings file serves both: kept together, a computer that ran
    // a pre-release first that day was never counted in the live database, nor the other way round.
    // ###########################################################################################
    [Fact]
    public async Task A_pre_releases_check_in_and_a_releases_are_remembered_apart()
    {
        using var workspace = new TempWorkspace();
        int sent = 0;

        Task<int> Post(FormUrlEncodedContent form)
        {
            sent++;
            return Task.FromResult(200);
        }

        try
        {
            string settings = workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}");
            UserSettings.LoadFrom(settings);

            UserSettings.CheckInsGoToTestServerForTests = true;
            Assert.True(await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon));

            // The release's is still due that day, and goes.
            UserSettings.CheckInsGoToTestServerForTests = false;
            Assert.True(OnlineServices.IsCheckInDue(OnlineServicesTests.Noon.AddHours(1)));
            Assert.True(await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon.AddHours(1)));
            Assert.Equal(2, sent);

            // Each under its own name - the release's under the names it had.
            UserSettings.Flush();
            System.Text.Json.Nodes.JsonObject file = System.Text.Json.Nodes.JsonNode.Parse(File.ReadAllText(settings))!.AsObject();
            Assert.Equal("2026-12-12", (string?)file["lastCheckInDay"]);
            Assert.Equal("2026-12-12", (string?)file["lastCheckInDayTest"]);

            // And neither is sent again that day.
            UserSettings.CheckInsGoToTestServerForTests = true;
            Assert.False(await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon.AddHours(2)));
            UserSettings.CheckInsGoToTestServerForTests = false;
            Assert.False(await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon.AddHours(2)));
            Assert.Equal(2, sent);
        }
        finally
        {
            UserSettings.CheckInsGoToTestServerForTests = false;
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // Another copy of CRT's check-in, read from the settings file, is taken only by a copy checking in to the same service: a
    // release's done that day does not stop a pre-release's, nor its day number become the pre-release's (2026-12-14).
    [Fact]
    public void Another_copys_check_in_is_read_for_the_service_this_copy_checks_in_to()
    {
        using var workspace = new TempWorkspace();
        string number = CheckInContract.NewDayNumber();

        try
        {
            UserSettings.LoadFrom(workspace.WriteFile(
                Guid.NewGuid().ToString("N") + ".json",
                "{\"lastCheckInDay\":\"2026-12-12\",\"checkInDayNumberTest\":\"" + number + "\",\"checkInDayNumberDayTest\":\"2026-12-12\"}"));

            UserSettings.CheckInsGoToTestServerForTests = false;
            Assert.Equal(new UserSettings.CheckInOnDisk("2026-12-12", null, null, false), UserSettings.ReadCheckInOnDisk());

            UserSettings.CheckInsGoToTestServerForTests = true;
            Assert.Equal(new UserSettings.CheckInOnDisk(null, number, "2026-12-12", false), UserSettings.ReadCheckInOnDisk());
        }
        finally
        {
            UserSettings.CheckInsGoToTestServerForTests = false;
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // ###########################################################################################
    // *** THE DAY NUMBER (owner request, 2026-12-12). *** Every check-in carries a random number made new each day, so the service
    // tells two identical computers behind one connection apart. A check-in nobody answered is sent again with the SAME number that
    // day - after a restart too, the number being a setting - so if its answer was only lost it still counts once; the next day the
    // number is new, so nothing links the days.
    // ###########################################################################################
    [Fact]
    public async Task The_check_in_sends_the_days_number_the_same_all_day_and_a_new_one_the_next()
    {
        using var workspace = new TempWorkspace();
        var numbersSent = new List<string>();

        async Task<int> Post(FormUrlEncodedContent form)
        {
            string body = await form.ReadAsStringAsync();
            string field = CheckInContract.DayNumberField + "=";
            numbersSent.Add(body.Split('&').Single(part => part.StartsWith(field, StringComparison.Ordinal))[field.Length..]);

            // The first is not answered (the service down), so it is sent again at the next launch.
            return numbersSent.Count == 1 ? 503 : 200;
        }

        try
        {
            string settings = workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}");
            UserSettings.LoadFrom(settings);

            await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon);

            // Unanswered, the number is kept - in the file, so a restart sends it again.
            UserSettings.Flush();
            Assert.Contains(numbersSent[0], File.ReadAllText(settings), StringComparison.Ordinal);
            UserSettings.LoadFrom(settings);
            await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon.AddHours(2));

            // Answered, it is let go of (code review, 2026-12-12): the settings file can be sent with feedback.
            UserSettings.Flush();
            Assert.DoesNotContain(numbersSent[0], File.ReadAllText(settings), StringComparison.Ordinal);
            Assert.DoesNotContain("checkInDayNumber", File.ReadAllText(settings), StringComparison.Ordinal);

            // Past midnight in Denmark it is another day, and another number.
            await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon.AddHours(11));

            Assert.Equal(3, numbersSent.Count);
            Assert.All(numbersSent, number => Assert.True(CheckInContract.IsDayNumber(number)));
            Assert.Equal(numbersSent[0], numbersSent[1]);
            Assert.NotEqual(numbersSent[1], numbersSent[2]);
        }
        finally
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // The day is the server's - Danish time - whatever the clock's own zone (code review, 2026-12-12): counted by the UTC day, a launch
    // at 23:30 UTC and one at 00:10 UTC were two days to CRT and one to the server. CRT.Data's CheckInContractTests hold the rule.
    [Fact]
    public void A_check_in_counts_for_the_servers_day()
    {
        Assert.Equal("2026-12-12", OnlineServices.CheckInDayOf(new DateTimeOffset(2026, 12, 12, 23, 30, 0, TimeSpan.FromHours(1))));
        Assert.Equal("2026-12-13", OnlineServices.CheckInDayOf(new DateTimeOffset(2026, 12, 12, 23, 30, 0, TimeSpan.Zero)));
        Assert.Equal("2026-12-13", OnlineServices.CheckInDayOf(new DateTimeOffset(2026, 12, 13, 0, 30, 0, TimeSpan.FromHours(-1))));
    }

    // A check-in nobody answered is not today's: the service down, an error page, or no connection at all - the next launch, the
    // same day, sends it again.
    [Theory]
    [InlineData(503)]
    [InlineData(404)]
    [InlineData(0)]
    public async Task A_check_in_the_service_did_not_answer_is_sent_again_at_the_next_launch(int status)
    {
        using var workspace = new TempWorkspace();
        int sent = 0;

        Task<int> Post(FormUrlEncodedContent form)
        {
            sent++;

            // 0: no connection - the request throws, as HttpClient does.
            return status == 0
                ? Task.FromException<int>(new HttpRequestException("No route to host"))
                : Task.FromResult(sent == 1 ? status : 200);
        }

        try
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));

            await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon);
            Assert.Null(UserSettings.LastCheckInDay);

            await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon.AddMinutes(5));
            Assert.Equal(2, sent);
        }
        finally
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // ###########################################################################################
    // *** A CRT LEFT OPEN COUNTS ON EVERY DAY IT IS IN USE (owner request, 2026-12-12: "What happens if the application is actually
    // never closed, but it is sitting opened on a machine that goes to sleep - will it then count for the next day?"). *** The look
    // every 15 minutes checks in once the server's day has moved on, and does nothing else - not even a line in the log, as it comes
    // 96 times a day. Here a whole day of looks: the first sends, the rest of the day is silent, the first look past midnight in
    // Denmark sends again - and with usage statistics unchecked no look sends, a new day or not.
    // ###########################################################################################
    [Fact]
    public async Task A_running_CRT_checks_in_again_once_the_servers_day_has_moved_on_and_is_silent_until_then()
    {
        using var workspace = new TempWorkspace();
        int sent = 0;

        Task<int> Post(FormUrlEncodedContent form)
        {
            sent++;
            return Task.FromResult(200);
        }

        static int CheckInLines(LoggedLines logged) =>
            logged.Lines.Count(line => line.Message.Contains("check-in", StringComparison.OrdinalIgnoreCase));

        try
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
            using LoggedLines logged = LoggedLines.Watch();

            Assert.True(OnlineServices.IsCheckInDue(OnlineServicesTests.Noon));
            Assert.True(await OnlineServices.CheckInIfDueAsync(Post, OnlineServicesTests.Noon));
            int linesOfTheCheckIn = CheckInLines(logged);

            // Every quarter of an hour until 00:15 in Denmark (23:15 UTC): nothing sent, nothing logged - midnight and the quarter
            // after it included, as no look sends in the half hour either side of midnight (AppConfig.CheckInLooksKeepFromMidnight;
            // code review loop, round 1: a clock some minutes fast sent the first look after its midnight while the server was still
            // on the old day).
            for (DateTimeOffset look = OnlineServicesTests.Noon.AddMinutes(15); look < OnlineServicesTests.Noon.AddHours(11).Add(AppConfig.CheckInLooksKeepFromMidnight); look = look.AddMinutes(15))
                Assert.False(await OnlineServices.CheckInIfDueAsync(Post, look));

            Assert.Equal(1, sent);
            Assert.Equal(linesOfTheCheckIn, CheckInLines(logged));

            // Half an hour past midnight in Denmark (23:30 UTC) - the computer left open, or woken from a night's sleep: the next
            // day's check-in.
            Assert.True(await OnlineServices.CheckInIfDueAsync(Post, OnlineServicesTests.Noon.AddHours(11).Add(AppConfig.CheckInLooksKeepFromMidnight)));
            Assert.Equal(2, sent);
            Assert.Equal("2026-12-13", UserSettings.LastCheckInDay);

            // Unchecked: no look sends, though a third day has come - and says nothing either.
            UserSettings.SendUsageStatistics = false;
            int linesBeforeUnchecked = CheckInLines(logged);
            Assert.False(OnlineServices.IsCheckInDue(OnlineServicesTests.Noon.AddDays(2)));
            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, OnlineServicesTests.Noon.AddDays(2)));
            Assert.Equal(2, sent);
            Assert.Equal(linesBeforeUnchecked, CheckInLines(logged));
        }
        finally
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // ###########################################################################################
    // *** NO LOOK SENDS IN THE HALF HOUR AFTER MIDNIGHT (code review loop, 2026-12-12, round 2). *** A launch at 00:05 in Denmark
    // checks in for the new day; the looks after it send nothing - neither the old day's check-in in that half hour (the server
    // would count it on the new day, and the day kept went back to the old one, so the next look sent a third) nor a second for
    // the new day after it - and the day kept never goes back.
    // ###########################################################################################
    [Fact]
    public async Task A_launch_just_after_midnight_is_the_only_check_in_of_its_day()
    {
        using var workspace = new TempWorkspace();
        int sent = 0;
        DateTimeOffset danishMidnight = OnlineServicesTests.Noon.AddHours(11);

        Task<int> Post(FormUrlEncodedContent form)
        {
            sent++;
            return Task.FromResult(200);
        }

        try
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));

            Assert.True(await OnlineServices.CheckInVersionAsync(Post, danishMidnight.AddMinutes(5)));
            Assert.Equal("2026-12-13", UserSettings.LastCheckInDay);

            for (DateTimeOffset look = danishMidnight.AddMinutes(20); look <= danishMidnight.AddHours(2); look = look.AddMinutes(15))
            {
                Assert.False(await OnlineServices.CheckInIfDueAsync(Post, look));
                Assert.Equal("2026-12-13", UserSettings.LastCheckInDay);
            }

            Assert.Equal(1, sent);
        }
        finally
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // ###########################################################################################
    // A computer offline the whole of a day, its connection back - or woken from sleep - round midnight: the looks in the half hour
    // either side of midnight send nothing (round 2: after midnight they sent the day gone by, which the server counted on the new
    // day, and the new day's came on top of it; round 4: with a clock running slow, one just before midnight did the same), the
    // first look after it checks in for the new day, once.
    // ###########################################################################################
    [Fact]
    public async Task Back_online_round_midnight_the_new_days_check_in_waits_for_the_half_hour_and_comes_once()
    {
        using var workspace = new TempWorkspace();
        int sent = 0;
        DateTimeOffset danishMidnight = OnlineServicesTests.Noon.AddHours(11);

        Task<int> Post(FormUrlEncodedContent form)
        {
            sent++;
            return Task.FromResult(200);
        }

        try
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));

            // The last check-in answered was the day before yesterday's (December 11th) - nothing on the 12th.
            Assert.True(await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon.AddDays(-1)));
            Assert.Equal("2026-12-11", UserSettings.LastCheckInDay);

            // 23:35 and 23:50 in Denmark, the 12th not checked in yet: nothing - a slow clock's moment may be the 13th on the server.
            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, danishMidnight.AddMinutes(-25)));
            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, danishMidnight.AddMinutes(-10)));
            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, danishMidnight.AddMinutes(10)));
            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, danishMidnight.AddMinutes(25)));
            Assert.Equal("2026-12-11", UserSettings.LastCheckInDay);

            Assert.True(await OnlineServices.CheckInIfDueAsync(Post, danishMidnight.AddMinutes(40)));
            Assert.Equal("2026-12-13", UserSettings.LastCheckInDay);
            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, danishMidnight.AddMinutes(55)));
            Assert.Equal(2, sent);
        }
        finally
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // ###########################################################################################
    // *** TWO COPIES OF CRT LEFT OPEN COUNT ONCE (code review loop, 2026-12-12, round 3). *** Each keeps the settings it read at
    // launch, so each look checked in on every later day with a number of its own. Before a look sends, the settings file is read
    // again: the other copy's check-in of the day there, and nothing is sent; its day number kept there (its check-in not answered
    // yet), and this copy sends that number, which the service counts once. The other copy is played by writing the file.
    // ###########################################################################################
    [Fact]
    public async Task A_look_takes_the_check_in_another_copy_of_CRT_did_today()
    {
        using var workspace = new TempWorkspace();
        var bodies = new List<string>();

        async Task<int> Post(FormUrlEncodedContent form)
        {
            bodies.Add(await form.ReadAsStringAsync());
            return 200;
        }

        string settings = workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}");

        // The other copy's write: its whole settings, as CRT writes them - only the check-in's fields differ.
        void OtherCopyWrites(string? lastCheckInDay, string? dayNumber, string? dayNumberDay)
        {
            UserSettings.Flush();
            System.Text.Json.Nodes.JsonObject file = System.Text.Json.Nodes.JsonNode.Parse(File.ReadAllText(settings))!.AsObject();
            file["lastCheckInDay"] = lastCheckInDay;
            file["checkInDayNumber"] = dayNumber;
            file["checkInDayNumberDay"] = dayNumberDay;
            File.WriteAllText(settings, file.ToJsonString());
        }

        try
        {
            UserSettings.LoadFrom(settings);
            Assert.True(await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon));

            // The next day the other copy checked in first: this one's look sends nothing, and takes the day.
            OtherCopyWrites("2026-12-13", null, null);
            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, OnlineServicesTests.Noon.AddDays(1)));
            Assert.Single(bodies);
            Assert.Equal("2026-12-13", UserSettings.LastCheckInDay);

            // The day after, the other copy's check-in is still waiting for its answer, its number kept: this one sends that number.
            string othersNumber = CheckInContract.NewDayNumber();
            OtherCopyWrites("2026-12-13", othersNumber, "2026-12-14");
            Assert.True(await OnlineServices.CheckInIfDueAsync(Post, OnlineServicesTests.Noon.AddDays(2)));
            Assert.Equal(2, bodies.Count);
            Assert.Contains(CheckInContract.DayNumberField + "=" + othersNumber, bodies[1], StringComparison.Ordinal);
            Assert.Equal("2026-12-14", UserSettings.LastCheckInDay);
        }
        finally
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // ###########################################################################################
    // *** "Send anonymous usage statistics" UNCHECKED IN ANOTHER COPY OF CRT STOPS THIS ONE'S CHECK-INS (code review loop,
    // 2026-12-12, round 4). *** The page promises "Unchecked, CRT sends neither", and a copy left open sent a check-in every later
    // day. Read as the setting reads: the file's value - or, with none there (a CRT 3.x or 4.0 save drops it), the marker file
    // beside the settings. Taken into this copy at its NEXT LOOK, though it checked in that day already (round 5: taken only by a
    // look about to send, a copy went on recording board views until the next day's), and the board views waiting there thrown
    // away, as the box does it.
    // ###########################################################################################
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Usage_statistics_unchecked_in_another_copy_of_CRT_stop_this_ones_check_ins_and_board_views(bool byTheMarkerAlone)
    {
        using var workspace = new TempWorkspace();
        int sent = 0;

        Task<int> Post(FormUrlEncodedContent form)
        {
            sent++;
            return Task.FromResult(200);
        }

        string settings = workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}");

        try
        {
            UserSettings.LoadFrom(settings);
            BoardViewReporter.LoadFrom(workspace.Path_(BoardViewReporter.FileName));
            Assert.True(await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon));
            BoardViewReporter.Record("Commodore/C64/250407", false, OnlineServicesTests.Noon);
            Assert.True(BoardViewReporter.HasWaiting);

            // The other copy unchecks it: the value in the settings file and the marker beside it, as its setter writes them -
            // or the marker alone, the value dropped by an older CRT's save.
            UserSettings.Flush();
            if (!byTheMarkerAlone)
                File.WriteAllText(settings, "{\"sendUsageStatistics\":false}");
            File.WriteAllText(Path.ChangeExtension(settings, ".no-usage-statistics"), "unchecked");

            // The next look, the same day - nothing due to send.
            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, OnlineServicesTests.Noon.AddMinutes(15)));
            Assert.False(UserSettings.SendUsageStatistics);
            Assert.False(BoardViewReporter.HasWaiting);

            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, OnlineServicesTests.Noon.AddDays(1)));
            Assert.Equal(1, sent);
        }
        finally
        {
            BoardViewReporter.LoadFrom(string.Empty);
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // ###########################################################################################
    // A day number another copy kept is sent even on a day this copy could not keep one of its own (code review loop, round 4):
    // only MAKING a number writes the settings, so only that is skipped - sent without one, the check-in was counted by connection
    // and setup beside the other copy's numbered one, two for one computer. The settings this copy could not write are played by a
    // folder that is a file; the other copy's number by settings read from another file afterwards.
    // ###########################################################################################
    [Fact]
    public async Task A_day_number_kept_for_the_day_is_sent_though_this_copy_could_not_keep_its_own()
    {
        using var workspace = new TempWorkspace();
        var bodies = new List<string>();
        DateTimeOffset day = new(2027, 6, 10, 12, 0, 0, TimeSpan.Zero);

        async Task<int> Post(FormUrlEncodedContent form)
        {
            bodies.Add(await form.ReadAsStringAsync());
            throw new HttpRequestException("No route to host");
        }

        try
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
            UserSettings.LoadFrom(Path.Combine(workspace.WriteFile("not-a-folder", "x"), "settings.json"));
            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, day));
            Assert.DoesNotContain(CheckInContract.DayNumberField + "=", bodies[0], StringComparison.Ordinal);

            string othersNumber = CheckInContract.NewDayNumber();
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json",
                "{\"checkInDayNumber\":\"" + othersNumber + "\",\"checkInDayNumberDay\":\"2027-06-10\"}"));

            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, day.AddMinutes(15)));
            Assert.Equal(2, bodies.Count);
            Assert.Contains(CheckInContract.DayNumberField + "=" + othersNumber, bodies[1], StringComparison.Ordinal);
        }
        finally
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // ###########################################################################################
    // A look coming while a check-in still waits for its answer - the launch's on a slow connection, or the look before - sends no
    // second one: it is not due, and asked to send anyway it refuses. The one under way then ends as it would have.
    // ###########################################################################################
    [Fact]
    public async Task No_second_check_in_is_sent_while_one_waits_for_its_answer()
    {
        using var workspace = new TempWorkspace();
        int sent = 0;
        var answer = new TaskCompletionSource<int>(TaskCreationOptions.RunContinuationsAsynchronously);

        Task<int> Post(FormUrlEncodedContent form)
        {
            sent++;
            return answer.Task;
        }

        Task<bool>? first = null;

        try
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));

            first = OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon);

            Assert.False(OnlineServices.IsCheckInDue(OnlineServicesTests.Noon.AddMinutes(15)));
            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, OnlineServicesTests.Noon.AddMinutes(15)));
            Assert.False(await OnlineServices.CheckInVersionAsync(Post, OnlineServicesTests.Noon.AddMinutes(15)));

            answer.SetResult(200);
            Assert.True(await first);
            Assert.Equal(1, sent);
            Assert.Equal("2026-12-12", UserSettings.LastCheckInDay);

            // Answered, the next day's look sends again.
            Assert.True(OnlineServices.IsCheckInDue(OnlineServicesTests.Noon.AddHours(11)));
        }
        finally
        {
            // The check-in under way ended BEFORE the settings are read again (code review loop, round 1): left running past an
            // assertion that failed, it noted its day in the next test's settings, or still held "one is being sent" as it began.
            answer.TrySetResult(200);

            if (first is not null)
                await first.WaitAsync(TimeSpan.FromSeconds(10));
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // ###########################################################################################
    // With no connection the look tries again every 15 minutes - its failure a WARNING once a day, every later failure that day only
    // information, or a day offline listed some 96 of them in "Errors and warnings". The next day's first failure is a warning again.
    // Days of their own (2027): which day a failure was last warned on is kept for the run, and another test's failure on the
    // check-in tests' usual day would make this one's first failure information.
    // ###########################################################################################
    [Fact]
    public async Task A_failed_check_in_is_tried_again_at_every_look_and_warned_about_once_a_day()
    {
        using var workspace = new TempWorkspace();
        int sent = 0;
        DateTimeOffset day = new(2027, 3, 10, 12, 0, 0, TimeSpan.Zero);

        Task<int> Post(FormUrlEncodedContent form)
        {
            sent++;
            return Task.FromException<int>(new HttpRequestException("No route to host"));
        }

        try
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
            using LoggedLines logged = LoggedLines.Watch();

            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, day));
            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, day.AddMinutes(15)));
            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, day.AddMinutes(30)));

            Assert.Equal(3, sent);
            Assert.Null(UserSettings.LastCheckInDay);
            Assert.Equal(1, logged.Count(LogCategory.WARN, "Online check-in failed"));
            Assert.Equal(2, logged.Count(LogCategory.INFO, "Online check-in failed again"));

            Assert.False(await OnlineServices.CheckInIfDueAsync(Post, day.AddDays(1)));
            Assert.Equal(4, sent);
            Assert.Equal(2, logged.Count(LogCategory.WARN, "Online check-in failed"));
        }
        finally
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // ###########################################################################################
    // An answer that is no answer - the service down, a proxy's error page - is tried again at every look too, but logged in full
    // only the first time a day, and in one line after (code review loop, 2026-12-12, round 1: a service down for a day had every
    // open CRT write the seven lines of a check-in 96 times into its log). Days of their own, as above.
    // ###########################################################################################
    [Fact]
    public async Task A_check_in_the_service_does_not_answer_is_logged_in_full_once_a_day()
    {
        using var workspace = new TempWorkspace();
        int sent = 0;
        DateTimeOffset day = new(2027, 4, 10, 12, 0, 0, TimeSpan.Zero);

        Task<int> Post(FormUrlEncodedContent form)
        {
            sent++;
            return Task.FromResult(503);
        }

        try
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
            using LoggedLines logged = LoggedLines.Watch();

            await OnlineServices.CheckInIfDueAsync(Post, day);
            await OnlineServices.CheckInIfDueAsync(Post, day.AddMinutes(15));
            await OnlineServices.CheckInIfDueAsync(Post, day.AddMinutes(30));

            // In full the first time - never as "completed", which it is not (code review loop, round 2) - then a line each.
            Assert.Equal(3, sent);
            Assert.Null(UserSettings.LastCheckInDay);
            Assert.Equal(1, logged.Count(LogCategory.INFO, "Online check-in not answered, tried again at the next look or launch:"));
            Assert.Equal(1, logged.Count(LogCategory.INFO, "HTTP:[503]"));
            Assert.Equal(2, logged.Count(LogCategory.INFO, "Online check-in not answered again (HTTP [503])"));
            Assert.Equal(0, logged.Count(LogCategory.INFO, "Online check-in completed"));

            // The next day it is said in full again.
            await OnlineServices.CheckInIfDueAsync(Post, day.AddDays(1));
            Assert.Equal(2, logged.Count(LogCategory.INFO, "Online check-in not answered, tried again at the next look or launch:"));
        }
        finally
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }

    // ###########################################################################################
    // A day number the settings could not keep is tried once a day, never at every look (code review loop, 2026-12-12, round 1):
    // each try writes the settings at once, and a settings file that cannot be written said "Failed to save settings" - up to three
    // times, each raising "Something went wrong" - at every look of a CRT left open offline. The check-ins still go, without a
    // number, as the first one did; the next day it is tried again. The settings file here cannot be written: its folder is a file.
    // ###########################################################################################
    [Fact]
    public async Task A_day_number_the_settings_cannot_keep_is_tried_once_a_day()
    {
        using var workspace = new TempWorkspace();
        var bodies = new List<string>();
        DateTimeOffset day = new(2027, 5, 10, 12, 0, 0, TimeSpan.Zero);

        async Task<int> Post(FormUrlEncodedContent form)
        {
            bodies.Add(await form.ReadAsStringAsync());
            throw new HttpRequestException("No route to host");
        }

        // Every write of the settings tried and failed - its retries too - before the lines are counted. A Flush with nothing
        // waiting still waits for a write the writer's own timer has under way.
        static void SettleSettingsWrites()
        {
            for (int tries = 0; tries < 20 && UserSettings.IsWritePendingForTests; tries++)
                UserSettings.Flush();

            UserSettings.Flush();
            Assert.False(UserSettings.IsWritePendingForTests);
        }

        static int SettingsNotSaved(LoggedLines logged) =>
            logged.Lines.Count(line => line.Message.Contains("Failed to save settings", StringComparison.Ordinal));

        try
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
            UserSettings.LoadFrom(Path.Combine(workspace.WriteFile("not-a-folder", "x"), "settings.json"));
            using LoggedLines logged = LoggedLines.Watch();
            SettleSettingsWrites();
            int beforeTheFirstLook = SettingsNotSaved(logged);

            await OnlineServices.CheckInIfDueAsync(Post, day);
            SettleSettingsWrites();
            int afterTheFirstLook = SettingsNotSaved(logged);
            Assert.True(afterTheFirstLook > beforeTheFirstLook);

            await OnlineServices.CheckInIfDueAsync(Post, day.AddMinutes(15));
            await OnlineServices.CheckInIfDueAsync(Post, day.AddMinutes(30));
            SettleSettingsWrites();

            Assert.Equal(afterTheFirstLook, SettingsNotSaved(logged));
            Assert.Equal(3, bodies.Count);
            Assert.All(bodies, body => Assert.DoesNotContain(CheckInContract.DayNumberField + "=", body, StringComparison.Ordinal));

            // The next day it is tried again.
            await OnlineServices.CheckInIfDueAsync(Post, day.AddDays(1));
            SettleSettingsWrites();
            Assert.True(SettingsNotSaved(logged) > afterTheFirstLook);
        }
        finally
        {
            UserSettings.LoadFrom(workspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        }
    }
}
