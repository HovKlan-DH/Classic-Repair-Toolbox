using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // ONE MAKER'S WAY OF ANSWERING - a model's "How CRT reads its points" (owner request, 2026-12-20: "I do want to support all scopes in
    // the list so do what you need to support this - then I will find people who can test this, once implemented").
    //
    // EVERY COMMAND SENT STAYS A VALUE OF THE MODEL (ScopeCommands; owner request, 2026-12-04: "do not use any builtin commands") - a
    // family is only how the ANSWERS are read, and how a value CRT works out is written for the scope:
    //
    //   - READ: every answer to a question CRT interprets is turned into the words and numbers Rigol's DS series answer, which is what
    //     the live screen, a deep capture, "Test deep capture" and "Try it" read - the trigger's status as "TD", "WAIT", "RUN", "AUTO"
    //     or "STOP", what it triggers on as "EDGE" or "PULS", an edge as "POS" or "NEG", a pulse as Rigol's "PGR", "PLES", "NGR" or
    //     "NLES", a channel shown as "1" or "0", every number plain ("1.00E+00V" is "1"), the points' scale as Rigol's ten numbers
    //     (WaveformPreamble), and the memory depth as a number of points. An answer CRT only puts back as it found it - the waveform
    //     reader's channel, mode, format and range, the trigger's sweep - stays the scope's own, less a header it echoes.
    //   - WRITE: a value CRT works out - a memory depth, channel 1's offset, a trigger level, a pulse's width - as the scope takes it.
    //     The inverse of READ for the same setting, so what was read is put back by writing it.
    //   - THE POINTS: a block of the trace as one unsigned byte a point (PointsAsync), whatever the scope sends them as.
    //   - WHAT IT CANNOT DO WITHOUT (Required), how its memory is read in parts (RangeOf, ReadsInParts), whether its depth is set
    //     (SetsDepth) and how many codes a division its points have (CodesPerDivision) - what "Test deep capture" holds it to.
    //
    // ONLY "RIGOL DS" IS TRIED ON A SCOPE (the owner's DS2202A). The others are written from their makers' programming guides and tried
    // against a simulated scope alone (tests' Simulated...) - "Test deep capture", passed on a person's own scope, is their proof.
    // ###########################################################################################
    public abstract class WaveformFamily
    {
        // As a model names it in "How CRT reads its points".
        public abstract string Name { get; }

        // In a sentence: "Rigol's DS and MSO series".
        public abstract string Makers { get; }

        // How many bytes of an answer a point takes - what a read's time is worked out from.
        public virtual int BytesPerPoint => 1;

        // The commands a deep capture and its live screen cannot do without.
        public virtual IReadOnlyList<ScopeCommand> Required => DeepCaptureCommands.Required;

        // Whether a capture sets the memory depth - false for a scope that picks it by itself, whose depths are then only what it holds.
        public virtual bool SetsDepth => true;

        // Whether the depth a scope answers may be one it picked by itself, which then follows the time per division - so a capture sets
        // the depth it wants though that is the very one answered (DeepMemoryReader).
        public virtual bool DepthMayBeItsOwn => false;

        // Whether the memory's scale counts the read range and not the memory - the range is then set by the depth the scope HAS once the
        // acquisition is done, or one that took another depth than it was given is read only in part (DeepMemoryReader).
        public virtual bool ScaleCountsTheRange => false;

        // Whether a full memory holds as many points as the depth set - false where the depth is only the most it takes, or the scope's own.
        public virtual bool MemoryIsItsDepth => false;

        // Whether a scope found with the depth `found`, and `given` another by a capture, is back at its own with `now` - `depths` the
        // model's own list of them.
        public virtual bool IsDepthBack(string found, string given, string now, IReadOnlyList<long> depths) =>
            string.Equals((found ?? string.Empty).Trim(), (now ?? string.Empty).Trim(), StringComparison.OrdinalIgnoreCase);

        // What there is to say of a depth put back that a scope's answers do not tell, a sentence - none for one whose answer is the
        // whole of it.
        public virtual string SaidOfDepth(string found, string now, IReadOnlyList<long> depths) => string.Empty;

        // What `set` is sent with where the scope does not take the value it is put back to (ScopeSetting.Otherwise) - null for nothing.
        public virtual string? Otherwise(ScopeCommand set) => null;

        // Whether a part of the memory is read by itself - false for a scope that sends all of it in one answer.
        public virtual bool ReadsInParts => true;

        // The codes a division its points have - Least to Most taken as right by "Test deep capture".
        public virtual (double Least, double Most) CodesPerDivision => (24.5, 25.5);

        // How long a capture waits between two looks at the trigger's status - a scope asked faster than it likes stays armed.
        public virtual TimeSpan StatusLookEvery => DeepMemoryReader.PollEvery;

        // Whether setting the trigger's sweep back makes the scope run in it - where "Run" itself names a sweep, and sent after the
        // sweep was put back would undo that.
        public virtual bool SweepSetsRunning => false;

        // Whether the live screen's points ARE the acquisition's record - a scope with no "screen's points" to ask for, whose record is
        // kept short while its screen is read (PrepareScreenAsync). A capture of a round then sets its depth every time, and the short
        // record is set again as it goes back to the live screen (DeepMemoryReader).
        public virtual bool ScreenIsTheRecord => false;

        // Whether the live screen's points are the acquisition's record THINNED to a screen's worth (BeforeScreenScaleAsync) - so that
        // once a capture has changed the record's length, its scale and its points have to be asked for anew
        // (VirtualScopeReader.ForgetSettings).
        public virtual bool ScreenIsThinnedRecord => false;

        // Whether "triggered" is said at ONE look only - an event the scope forgets once it was asked, though its memory still fills.
        // A capture then takes a status of waiting after it for what it is, the rest of the fill, never for a trigger that was none -
        // and an event kept from before it was armed is let go of first (DeepMemoryReader.ForgetTriggerSeenAsync).
        public virtual bool TriggeredIsSeenOnce => false;

        // Whether a trigger type's command names the channel it looks at, and so moves the trigger there (ScopeTriggerTypes.MovesChannel).
        public virtual bool SetsTriggerChannel(string command) => false;

        // The commands of its makers' programming guides - written into a model's empty values as it is chosen in the editor, never sent
        // from here (RigolDsCommands).
        public abstract IReadOnlyDictionary<ScopeCommand, string> Commands { get; }

        // ###########################################################################################
        // `model` with the family's commands in every EMPTY value - what stands in the others stays.
        // ###########################################################################################
        public MainDocument.OscilloscopeRow Filled(MainDocument.OscilloscopeRow model) =>
            OscilloscopeModelRules.With(model, copy =>
            {
                foreach ((ScopeCommand command, string text) in this.Commands)
                {
                    ScopeModelField field = ScopeModelFields.Of(command);

                    if (field.Get(copy).Trim().Length == 0)
                    {
                        field.Set(copy, text);
                    }
                }
            });

        // ###########################################################################################
        // *** THE FAMILY CHOSEN FOR A MODEL (the editor): ITS COMMANDS IN EVERY EMPTY VALUE, AND IN THE PLACE OF EVERY OTHER MAKER'S *** -
        // nobody typed those, and to this maker's scope each is an unknown command (code reviews, 2026-12-23: chosen as Rigol's first and
        // Siglent's then, a model kept Rigol's in every box; and copied from a published Rigol, which writes ":SINGLE" for the guide's
        // ":SINGle", it kept those too). Emptied where this family has no such command. What is no maker's was typed, and stays.
        //
        // `before` is the way the model was read until now - only that maker's are replaced then. A model naming none (null: "No deep
        // capture" was picked, whenever that was) says nothing of who filled it: any known maker's are, but for those this family has too.
        // ###########################################################################################
        public MainDocument.OscilloscopeRow FilledInPlaceOf(
            WaveformFamily? before, MainDocument.OscilloscopeRow model, IReadOnlyList<MainDocument.OscilloscopeRow> published)
        {
            ArgumentNullException.ThrowIfNull(published);

            bool IsAnotherMakers(ScopeCommand command, string held) => before is null
                ? !this.Has(command, held, published) && WaveformFamilies.Known.Any(family => family != this && family.Has(command, held, published))
                : before != this && before.Has(command, held, published);

            return OscilloscopeModelRules.With(model, copy =>
            {
                foreach (ScopeModelField field in ScopeModelFields.All)
                {
                    if (field.Command is not ScopeCommand command)
                    {
                        continue;
                    }

                    string held = field.Get(copy).Trim();

                    if (held.Length == 0 || IsAnotherMakers(command, held))
                    {
                        field.Set(copy, this.Commands.GetValueOrDefault(command, string.Empty));
                    }
                }
            });
        }

        // ###########################################################################################
        // Whether `text` is this maker's own command for that value: the one of its guides (Commands), or what a published model read this
        // way has there - ":CLEAR" for a Rigol's statistics, "*CLS" for a Keysight's. Capitals say nothing in SCPI - but the ":" a command
        // starts with does: ":STOP" is no "STOP" of the older Siglent series.
        // ###########################################################################################
        internal bool Has(ScopeCommand command, string text, IReadOnlyList<MainDocument.OscilloscopeRow> published)
        {
            bool IsIt(string? its) => string.Equals(its?.Trim(), text.Trim(), StringComparison.OrdinalIgnoreCase);

            return (this.Commands.TryGetValue(command, out string? own) && IsIt(own))
                   || published.Any(row => WaveformFamilies.FamilyOf(row.WaveformReading) == this && IsIt(ScopeModelFields.Of(command).Get(row)));
        }

        // What the scope answered to the model's `query`, as CRT reads answers.
        public virtual string Read(ScopeCommand query, string answer) => (answer ?? string.Empty).Trim();

        // `value`, as CRT says it, as the scope takes it for the model's `set`.
        public virtual string Write(ScopeCommand set, string value) => value;

        // The same for a value PUT BACK - one the scope answered - where that is not always what set it: `depths` the model's own list.
        public virtual string WriteBack(ScopeCommand set, string value, IReadOnlyList<long> depths) => this.Write(set, value);

        // ###########################################################################################
        // The model's `query` asked, and its answer as CRT reads answers. A VALUE HOLDING SEVERAL QUESTIONS - a status a scope says in
        // more than one answer, ":OPERegister:CONDition?;:TER?" - has each asked on its own and their answers joined by ";", in the
        // value's order, for Read to take apart. One whose answer is no line - a scale sent as a block of bytes - or is put together
        // from other readings is a family's own. Nothing is sent for a reading the model has no command for, and nothing is its
        // answer: an empty line sent leaves a scope with nothing to answer, and CRT waiting for it.
        // ###########################################################################################
        public virtual async Task<string> AskAsync(IScopeClient scope, ScopeCommands commands, ScopeCommand query, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(scope);
            ArgumentNullException.ThrowIfNull(commands);

            string text = commands[query];

            if (text.Length == 0)
            {
                return string.Empty;
            }

            string[] answers = await this.AskEachAsync(scope, text, cancellationToken).ConfigureAwait(false);
            return this.Read(query, string.Join(";", answers));
        }

        // ###########################################################################################
        // THE QUESTIONS A VALUE HOLDS, each to be asked on its own: "A?;:B?" is two (ScopeFormatting.SplitCommands - split only at a
        // ";" before ":" or "*"). A family whose commands start with neither splits its own way. Whoever asks a model's value line by
        // line - this family, and the "Oscilloscope" tab's own palettes - asks these, and joins the answers by ";" for Read.
        // ###########################################################################################
        public virtual IReadOnlyList<string> QuestionsOf(string value) => ScopeFormatting.SplitCommands(value);

        // ###########################################################################################
        // The points the waveform reader is set to, one unsigned byte each as Rigol sends them - null for an answer that is no block of
        // points. `range` is the part of the memory a deep read asks for - `Count` points from its point `First`, 1 the first - which
        // the reader has set already by the model's range commands; a scope that takes its range with the question itself fills it in
        // here. None for the screen's points.
        // ###########################################################################################
        public virtual async Task<byte[]?> PointsAsync(
            IScopeClient scope, ScopeCommands commands, (long First, long Count)? range, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(scope);
            ArgumentNullException.ThrowIfNull(commands);

            byte[] raw = await scope.QueryBinaryBlockAsync(commands[ScopeCommand.QueryWaveformData], cancellationToken).ConfigureAwait(false);
            return ScopePayloadParser.TryExtractBinaryPayload(raw, out byte[] payload) ? this.CodesOf(payload) : null;
        }

        // A block's bytes as unsigned codes - as they came, for a scope that sends them so.
        protected virtual byte[] CodesOf(byte[] payload) => payload;

        // ###########################################################################################
        // THE WAVEFORM READER SET TO THE SCREEN'S POINTS, a byte each, and the settings that put it back as it was found - Rigol's way:
        // its channel, mode and format asked, then the model's "Waveform from screen" and "Waveform as bytes" sent.
        // ###########################################################################################
        public virtual async Task<IReadOnlyList<ScopeSetting>> PrepareScreenAsync(IScopeClient scope, ScopeCommands commands, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(scope);
            ArgumentNullException.ThrowIfNull(commands);

            string source = await this.AskAsync(scope, commands, ScopeCommand.QueryWaveformSource, cancellationToken).ConfigureAwait(false);
            string mode = await this.AskAsync(scope, commands, ScopeCommand.QueryWaveformMode, cancellationToken).ConfigureAwait(false);
            string format = await this.AskAsync(scope, commands, ScopeCommand.QueryWaveformFormat, cancellationToken).ConfigureAwait(false);

            await WaveformFamily.SendAllAsync(scope, commands[ScopeCommand.WaveformFromScreen], cancellationToken).ConfigureAwait(false);
            await WaveformFamily.SendAllAsync(scope, commands[ScopeCommand.WaveformAsBytes], cancellationToken).ConfigureAwait(false);

            return
            [
                commands.Setting(ScopeCommand.SetWaveformSource, ScopeCommand.QueryWaveformSource, source),
                commands.Setting(ScopeCommand.SetWaveformMode, ScopeCommand.QueryWaveformMode, mode),
                commands.Setting(ScopeCommand.SetWaveformFormat, ScopeCommand.QueryWaveformFormat, format),
            ];
        }

        // Each command of a value on its own (ScopeFormatting.SplitCommands) - nothing for an empty one.
        protected static async Task SendAllAsync(IScopeClient scope, string text, CancellationToken cancellationToken)
        {
            foreach (string command in ScopeFormatting.SplitCommands(text))
            {
                await scope.SendAsync(command, cancellationToken).ConfigureAwait(false);
            }
        }

        // ###########################################################################################
        // EVERY QUESTION OF A VALUE THAT HOLDS SEVERAL (QuestionsOf), each asked on its own and its answer trimmed. Nothing asked,
        // and no answers, for an empty value. A scope answers a message of several questions on one line, but not every firmware
        // does it alike - asked one by one, each answer is a line of its own.
        // ###########################################################################################
        protected async Task<string[]> AskEachAsync(IScopeClient scope, string text, CancellationToken cancellationToken)
        {
            IReadOnlyList<string> questions = this.QuestionsOf(text);
            var answers = new string[questions.Count];

            for (int i = 0; i < questions.Count; i++)
            {
                answers[i] = (await scope.QueryLineAsync(questions[i], cancellationToken).ConfigureAwait(false) ?? string.Empty).Trim();
            }

            return answers;
        }

        // ###########################################################################################
        // What the waveform reader's start and stop are set to for `count` points of the memory from its point `first` (1 the first) -
        // Rigol's the first and the last point.
        // ###########################################################################################
        public virtual (string Start, string Stop) RangeOf(long first, long count) =>
            (first.ToString(CultureInfo.InvariantCulture), (first + count - 1).ToString(CultureInfo.InvariantCulture));

        // ###########################################################################################
        // Before the screen's scale is asked: whatever makes the waveform reader give the screen's points for the settings as they are
        // now - nothing on a scope with a mode for it.
        // ###########################################################################################
        public virtual Task BeforeScreenScaleAsync(IScopeClient scope, ScopeCommands commands, CancellationToken cancellationToken) => Task.CompletedTask;

        public override string ToString() => this.Name;
    }

    // ###########################################################################################
    // RIGOL'S DS AND MSO SERIES - answers read as they come: every other family's are turned into these (their DHO and MHO kin's too,
    // where they differ - RigolDhoFamily).
    // ###########################################################################################
    public sealed class RigolDsFamily : WaveformFamily
    {
        public static readonly RigolDsFamily Instance = new();

        private RigolDsFamily()
        {
        }

        public override string Name => WaveformFamilies.RigolDs;

        public override string Makers => "Rigol's DS and MSO series";

        public override bool MemoryIsItsDepth => true;

        public override IReadOnlyDictionary<ScopeCommand, string> Commands => RigolDsCommands.Commands;
    }

    // ###########################################################################################
    // WHAT A SCOPE'S ANSWER IS TURNED INTO (WaveformFamily.Read) - the pieces every maker's reading shares: an echoed header taken
    // off, a number with its unit read, and Rigol's words.
    // ###########################################################################################
    public static class ScopeAnswers
    {
        public const string Triggered = "TD";
        public const string Waiting = "WAIT";
        public const string Running = "RUN";
        public const string OnItsOwn = "AUTO";
        public const string Stopped = "STOP";

        public const string Edge = "EDGE";
        public const string Pulse = "PULS";

        public const string Rising = "POS";
        public const string Falling = "NEG";

        public const string HighLonger = "PGR";
        public const string HighShorter = "PLES";
        public const string LowLonger = "NGR";
        public const string LowShorter = "NLES";

        public const string Shown = "1";
        public const string Hidden = "0";

        public const string Channel1 = "CHAN1";

        // A pulse as Rigol says it - high or low, longer or shorter than a width.
        public static string PulseOf(bool high, bool longer) => (high, longer) switch
        {
            (true, true) => HighLonger,
            (true, false) => HighShorter,
            (false, true) => LowLonger,
            (false, false) => LowShorter,
        };

        // ###########################################################################################
        // An answer less the header a scope echoes before it: "C1:VDIV 1.00E+00V" is "1.00E+00V", "TRMD AUTO" is "AUTO" - everything
        // after the first space, where what stands before it is a word of letters, digits, ":" and "_" that is no number. An answer
        // with no such header is as it was.
        // ###########################################################################################
        public static string WithoutHeader(string? answer)
        {
            string text = (answer ?? string.Empty).Trim();
            int space = text.IndexOf(' ', StringComparison.Ordinal);

            if (space <= 0)
            {
                return text;
            }

            string head = text[..space];
            bool isHeader = char.IsLetter(head[0]) && head.All(letter => char.IsLetterOrDigit(letter) || letter is ':' or '_')
                            && !double.TryParse(head, NumberStyles.Float, CultureInfo.InvariantCulture, out _);

            return isHeader ? text[(space + 1)..].Trim() : text;
        }

        // The units a scope writes after a number, longest first - "pts" before "s", which it ends in; "Sa" is how Siglent's older
        // series say samples a second ("500.0kSa").
        private static readonly string[] Units = ["Sa/s", "pts", "Sa", "Hz", "V", "s"];

        // ###########################################################################################
        // A number as a scope says it, plain: "1.00E+00V" and "+1.0E+0" are "1", "500mV" is "0.5", "5.00E-04S" is "0.0005", "1.00GSa/s"
        // is "1000000000", "14Mpts" is "14000000" - a sign, digits, an exponent, then perhaps a prefix (p, n, u, m, k, M, G) and a unit
        // (Units, capitals aside). The older command sets write a unit in capitals, where "MV" is millivolts and "MS" milliseconds - no
        // scope answers megavolts - while "MSa/s", "Mpts" and "MHz" are millions. The answer as it was, where it is no such number.
        // ###########################################################################################
        public static string Number(string? answer, bool prefixedByItself = false)
        {
            string text = (answer ?? string.Empty).Trim();

            return ScopeAnswers.TryNumber(text, prefixedByItself, out double value)
                ? value.ToString("R", CultureInfo.InvariantCulture)
                : text;
        }

        // The number of `answer` - with `prefixedByItself`, a prefix with no unit after it counts ("14M" is 14,000,000).
        public static bool TryNumber(string? answer, bool prefixedByItself, out double value)
        {
            value = 0;
            string text = (answer ?? string.Empty).Trim();

            if (text.Length == 0)
            {
                return false;
            }

            // The number's own characters - an "E" only where an exponent's digits follow it.
            int end = 0;
            bool seenDigit = false;
            while (end < text.Length)
            {
                char letter = text[end];
                if (char.IsAsciiDigit(letter))
                {
                    seenDigit = true;
                }
                else if (letter is '+' or '-')
                {
                    if (end != 0 && text[end - 1] is not ('e' or 'E'))
                    {
                        break;
                    }
                }
                else if (letter is 'e' or 'E')
                {
                    int after = end + 1;
                    if (after < text.Length && text[after] is '+' or '-')
                    {
                        after++;
                    }

                    if (!seenDigit || after >= text.Length || !char.IsAsciiDigit(text[after]))
                    {
                        break;
                    }
                }
                else if (letter != '.')
                {
                    break;
                }

                end++;
            }

            if (!seenDigit || !double.TryParse(text[..end], NumberStyles.Float, CultureInfo.InvariantCulture, out double number) || !double.IsFinite(number))
            {
                return false;
            }

            string rest = text[end..].Trim();
            if (rest.Length == 0)
            {
                value = number;
                return true;
            }

            string? unit = ScopeAnswers.Units.FirstOrDefault(known => rest.EndsWith(known, StringComparison.OrdinalIgnoreCase));
            string prefix = unit is null ? rest : rest[..^unit.Length].Trim();

            // A unit by itself, a prefix before a unit - or, asked for, a prefix by itself.
            if (prefix.Length == 0)
            {
                value = number;
                return true;
            }

            if (prefix.Length != 1 || (unit is null && !prefixedByItself))
            {
                return false;
            }

            bool isVoltsOrSeconds = unit is "V" or "s";
            double? scale = prefix[0] switch
            {
                'p' or 'P' => 1e-12,
                'n' or 'N' => 1e-9,
                'u' or 'U' or 'µ' => 1e-6,
                'm' => 1e-3,
                'k' or 'K' => 1e3,
                'M' => isVoltsOrSeconds ? 1e-3 : 1e6,
                'G' => 1e9,
                _ => null,
            };

            if (scale is not double by)
            {
                return false;
            }

            value = number * by;
            return true;
        }

        // ###########################################################################################
        // A number with its sign turned, plain - for a setting a scope counts the other way round from Rigol (a channel's offset as the
        // volts in the middle of the screen, where Rigol's is how far 0 V stands from it). Never "-0"; the answer as it was, where it
        // is no number.
        // ###########################################################################################
        public static string Negated(string? answer)
        {
            string text = (answer ?? string.Empty).Trim();

            if (!ScopeAnswers.TryNumber(text, prefixedByItself: false, out double value))
            {
                return text;
            }

            return (value == 0 ? 0 : -value).ToString("R", CultureInfo.InvariantCulture);
        }

        // ###########################################################################################
        // A scale as Rigol's ten numbers (WaveformPreamble): `points` of the trace, `xIncrement` seconds apart, its point
        // `xReference` at `xOrigin` seconds from the trigger, and a code worth `yIncrement` volts, with
        // volts = (code - yOrigin - yReference) x yIncrement. What a family hands back for a scale its scope says another way.
        // ###########################################################################################
        public static string Preamble(long points, double xIncrement, double xOrigin, double xReference, double yIncrement, double yOrigin, double yReference)
        {
            static string Plain(double value) => value.ToString("R", CultureInfo.InvariantCulture);

            return string.Join(
                ",",
                "0",
                "0",
                points.ToString(CultureInfo.InvariantCulture),
                "1",
                Plain(xIncrement),
                Plain(xOrigin),
                Plain(xReference),
                Plain(yIncrement),
                Plain(yOrigin),
                Plain(yReference));
        }

        // Whether `answer` is one of `words`, capitals aside.
        public static bool Is(string? answer, params string[] words)
        {
            string text = (answer ?? string.Empty).Trim();
            return words.Any(word => string.Equals(text, word, StringComparison.OrdinalIgnoreCase));
        }
    }
}
