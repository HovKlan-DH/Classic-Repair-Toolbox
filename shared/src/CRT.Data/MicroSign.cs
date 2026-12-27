using System.Text.RegularExpressions;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // THE MICRO SIGN, AS A SETTING IS SHOWN (owner request, 2026-12-03: "Can it (everywhere shown) show the real micro-symbol instead of
    // "u"?"): "50us" is shown "50µs". STORED IT STAYS "50us" - the published data's 13,862 baselines, the scope models' steps and what CRT
    // 4.0 reads - so nothing is converted, and only what is drawn for somebody to read goes through here. A box that is typed in shows what it
    // stores, as that is what it would put back.
    // ###########################################################################################
    public static partial class MicroSign
    {
        public const string Sign = "µ";

        // `text` with its "u"s between a number and a unit as the sign: "T/DIV 50us", "-0.2 uS", "16.7uV".
        public static string Shown(string? text) => string.IsNullOrEmpty(text) ? string.Empty : MicroSign.Written().Replace(text, Sign);

        [GeneratedRegex(@"(?<=[0-9] ?)u(?=[sSVAFH](?![A-Za-z]))", RegexOptions.CultureInvariant)]
        private static partial Regex Written();
    }
}
