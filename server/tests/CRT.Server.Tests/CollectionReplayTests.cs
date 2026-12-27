using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using CRT.Server.Handlers.Collections;
using Handlers.DataHandling;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // The page's second script, which replays a deep capture (CollectionReplay). No test runs a browser: what is held here is that the
    // browser will run it at all - its hash, its line ends, its characters - and that it reads a recording by the numbers CRT writes one by.
    // ###########################################################################################
    public sealed class CollectionReplayTests
    {
        // A browser hashes a script's text with every line end made "\n" - so a script of other line ends would be refused.
        [Fact]
        public void The_script_is_as_a_browser_hashes_it()
        {
            Assert.DoesNotContain('\r', CollectionReplay.Script);
            Assert.DoesNotContain("</script", CollectionReplay.Script, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("<!--", CollectionReplay.Script, StringComparison.Ordinal);
            Assert.All(CollectionReplay.Script, c => Assert.True(c is '\n' or (>= ' ' and <= '~'), $"[{c}]"));
            Assert.Equal("sha256-" + Convert.ToBase64String(SHA256.HashData(Encoding.UTF8.GetBytes(CollectionReplay.Script))), CollectionReplay.ScriptHash);
        }

        // Fixed text: no address of anything, and nothing it could run a typed text with.
        [Fact]
        public void The_script_runs_no_text_and_writes_no_markup()
        {
            foreach (string way in new[] { "innerHTML", "outerHTML", "insertAdjacentHTML", "document.write", "eval(", "new Function", "http" })
                Assert.DoesNotContain(way, CollectionReplay.Script, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // *** THE SCRIPT DECODES WHAT CRT.Data ENCODES *** - by the coder's own numbers. One changed on one side alone fails here: the
        // script would show no recording at all, its checksum being another.
        // ###########################################################################################
        [Fact]
        public void The_script_reads_a_recording_by_the_coder_s_own_numbers()
        {
            Type coder = typeof(OscilloscopeRecording).GetNestedType("PointCoder", BindingFlags.NonPublic)!;

            object Constant(Type type, string name) => type.GetField(name, BindingFlags.NonPublic | BindingFlags.Static)!.GetRawConstantValue()!;

            Assert.Contains($"var FORMAT_VERSION = {Constant(typeof(OscilloscopeRecording), "FormatVersion")};", CollectionReplay.Script, StringComparison.Ordinal);
            Assert.Contains($"var MOST_HEADER_BYTES = {OscilloscopeRecording.MaximumHeaderBytes};", CollectionReplay.Script, StringComparison.Ordinal);
            Assert.Contains($"var MOST_POINTS = {CollectionRecording.MaximumPoints};", CollectionReplay.Script, StringComparison.Ordinal);
            Assert.Contains($"var PROBABILITY_BITS = {Constant(coder, "ProbabilityBits")};", CollectionReplay.Script, StringComparison.Ordinal);
            Assert.Contains($"var ADAPT_SHIFT = {Constant(coder, "AdaptShift")};", CollectionReplay.Script, StringComparison.Ordinal);
            Assert.Contains($"var LEAST_RANGE = 0x{(uint)Constant(coder, "LeastRange"):x8};", CollectionReplay.Script, StringComparison.Ordinal);
            Assert.Contains($"var PHASES = {Constant(coder, "Phases")};", CollectionReplay.Script, StringComparison.Ordinal);
            Assert.Contains($"var VALUES = {Constant(coder, "Values")};", CollectionReplay.Script, StringComparison.Ordinal);

            byte[] signature = (byte[])typeof(OscilloscopeRecording).GetField("Signature", BindingFlags.NonPublic | BindingFlags.Static)!.GetValue(null)!;
            Assert.Contains("var SIGNATURE = [" + string.Join(", ", signature.Select(b => $"0x{b:x2}")) + "];", CollectionReplay.Script, StringComparison.Ordinal);
        }

        // Every field of a recording's header the script reads is one CRT writes, by its very name.
        [Fact]
        public void The_script_reads_the_header_s_own_fields()
        {
            string json = System.Text.Json.JsonSerializer.Serialize(
                CRT.Data.Tests.TestRecording.Header(10) with { ScreenDivisionsDown = 10, CounterHertz = 1000 });

            foreach (string field in new[]
            {
                "points", "secondsPerPoint", "firstPointSeconds", "voltsPerCode", "zeroCode", "screenDivisions", "screenDivisionsDown",
                "secondsPerDivision", "voltsPerDivision", "channelOffset", "triggerLevel", "triggerSlope", "counterHertz"
            })
            {
                Assert.Contains($"\"{field}\":", json, StringComparison.Ordinal);
                Assert.Contains($"h.{field}", CollectionReplay.Script, StringComparison.Ordinal);
            }
        }

        // And every part of a view, as RecordingView writes it.
        [Fact]
        public void The_script_reads_a_view_s_own_parts()
        {
            string text = new RecordingView(5e-7, 1, 0.75, 2.6e-5, 0.4, "falling", new PulseTrigger(true, false, 5e-7), 1e-6).ToText();

            foreach (string part in text.Split("; ").Select(part => part.Split('=')[0].ToLowerInvariant()))
                Assert.Contains(part is "edge" or "pulse" ? $"values.{part}" : $"number(\"{part}\")", CollectionReplay.Script, StringComparison.Ordinal);

            // And a link's part of its time selected (CollectionViewLinks).
            Assert.Contains("number(\"selectfrom\")", CollectionReplay.Script, StringComparison.Ordinal);
            Assert.Contains("number(\"selectto\")", CollectionReplay.Script, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // A LINK TO A VIEW IS WRITTEN AS RecordingView READS IT (2026-12-08): "Copy link" sends the view the script writes, and the
        // server keeps only what RecordingView reads of it - every part by its very name, the edge in its words, a pulse in PulseTrigger's.
        // ###########################################################################################
        [Fact]
        public void The_script_writes_a_view_as_RecordingView_reads_it()
        {
            string text = new RecordingView(5e-7, 1, 0.75, 2.6e-5, 0.4, "falling", new PulseTrigger(true, false, 5e-7), 1e-6).ToText();

            foreach (string part in text.Split("; ").Select(part => part.Split('=')[0]))
                Assert.Contains($"\"{part}=\"", CollectionReplay.Script, StringComparison.Ordinal);

            foreach (string piece in new[] { "\"selectFrom=\"", "\"selectTo=\"", "\"falling\"", "\"either\"", "\"rising\"", "\"high\"", "\"low\"" })
                Assert.Contains(piece, CollectionReplay.Script, StringComparison.Ordinal);

            // As JavaScript writes its numbers: what the server reads back is the view.
            Assert.NotNull(CollectionViewLinks.Canonical("timeDiv=5e-7; voltsDiv=0.5; trigger=0.3; edge=either; pulse=low>1.2e-7; triggerAt=-0.000026; offset=1e-6; zero=-0.5; selectFrom=-1e-7; selectTo=2e-7"));
        }
    }
}
