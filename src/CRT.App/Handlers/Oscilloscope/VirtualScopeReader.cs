using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Threading;
using System.Threading.Tasks;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // ONE READING OF AN OSCILLOSCOPE'S SCREEN, for the live screen of "Capture from oscilloscope pin-by-pin" (owner request,
    // 2026-11-30: "do fetch the data as fast as possible"): the raw points of every channel shown, and - when asked, once a second - the settings they are
    // drawn by. Measured on a DS2202A over the network: a channel's 1400 points in about 5 ms, the settings about 40 ms.
    //
    // *** AS FAST AS POSSIBLE IS NOT AS OFTEN AS POSSIBLE (measured the same day, owner report: "the image on screen does not
    // actually seem to update very fast"). *** Asked for points 210 times a second, the DS2202A answered every time - with
    // the SAME points, a new trace once every 2 to 5 seconds: busy answering, it hardly took any. Given 40 ms or more
    // between readings it hands out a new trace about 11 times a second, its most however long the pause. So the
    // reading pauses between readings (BaselineCaptureWindow), and a frame with the points of the one before is no new
    // trace (HasSamePointsAs).
    //
    // EVERY COMMAND IS THE MODEL'S (ScopeCommands; owner request, 2026-12-04: "do not use any builtin commands") - the answers read as
    // Rigol's DS1000Z, DS2000A and their MSO kin give them - and CHANNEL 1 ONLY (owner decision, 2026-11-30: "Do not use
    // channel 2 - I do not use that ... And CRT does not for now need to support that") - nothing is asked of another
    // channel: the DS2202A, its channel 2 switched off, answered 0 V/div for its scale, and its network port hung on that
    // value sent back. Only the waveform reader is set - its points of the screen, a byte each - and PrepareAsync hands
    // back what puts it as it was. Never a format argument to anything: the DS2202A's firmware 00.03.06 hung its network
    // port on ":DISPLAY:DATA? ON,OFF,PNG" until it was switched off.
    // ###########################################################################################
    public sealed class VirtualScopeReader
    {
        public const int Channels = 1;

        // How long a scale that has not followed the time per division is asked for again (ReadScaleAsync), how often, and how far its
        // screen's width may be from the last one's and still agree. (The first is a reader's own, so that a test says how long - by the
        // clock, a busy machine gave up after one ask where the test counted three: the flake hunt, 2026-12-11.)
        internal TimeSpan ScaleSettlesWithin { get; init; } = TimeSpan.FromSeconds(0.5);

        internal static readonly TimeSpan ScaleAskedAgainAfter = TimeSpan.FromMilliseconds(40);

        internal const double SameWidth = 0.02;

        private readonly IScopeClient thisScope;
        private readonly ScopeCommands thisCommands;
        private readonly ScopeCounter? thisCounter;
        private readonly int thisDivisionsDown;
        private VirtualScopeSettings? thisSettings;

        // The screen's width in divisions as the last scale read said it - null before the first (ReadScaleAsync).
        private double? thisDivisionsAcross;

        // Whether the waveform reader reads channel 1 now - set only once.
        private bool thisReadsChannel1;

        // `commands` the model's, `counter` its own frequency counter, asked with the settings - null not asked - and `divisionsDown` those
        // down its screen.
        public VirtualScopeReader(
            IScopeClient scope,
            ScopeCommands commands,
            ScopeCounter? counter = null,
            int divisionsDown = Geometry.VirtualScopeGeometry.VerticalDivisions)
        {
            ArgumentNullException.ThrowIfNull(commands);

            this.thisScope = scope;
            this.thisCommands = commands;
            this.thisCounter = counter;
            this.thisDivisionsDown = divisionsDown;
        }

        // The settings last read, null before the first reading.
        public VirtualScopeSettings? Settings => this.thisSettings;

        // ###########################################################################################
        // The trigger's status now - "TD" triggered, "AUTO" running on its own, "WAIT", "RUN", "STOP" - asked at every
        // reading while a capture waits for the probe (ProbeTouch).
        // ###########################################################################################
        public Task<string> ReadTriggerStatusAsync(CancellationToken cancellationToken) =>
            this.Ask(ScopeCommand.QueryActiveTrigger, cancellationToken);

        // ###########################################################################################
        // Channel 1's 0 V moved `steps` up (down, less than 0), as ZeroPosition goes (owner request, 2026-12-02). Nothing is sent where the
        // scale it answers is none - a channel switched off says 0 V a division, and a value worked out from that hung a DS2202A's
        // network port - nor by a model without "Set channel 1 offset". Whether it was sent.
        // ###########################################################################################
        public async Task<bool> MoveZeroAsync(int steps, CancellationToken cancellationToken)
        {
            if (!this.thisCommands.Has(ScopeCommand.SetChannelOffset))
            {
                return false;
            }

            double scale = VirtualScopeReader.Number(await this.Ask(ScopeCommand.QueryVoltsDiv, cancellationToken), "volts per division");
            double offset = VirtualScopeReader.Number(await this.Ask(ScopeCommand.QueryChannelOffset, cancellationToken), "channel offset");

            if (scale <= 0)
            {
                return false;
            }

            string moved = ZeroPosition.Moved(offset, scale, steps).ToString("0.######", CultureInfo.InvariantCulture);

            await this.SendAllAsync(ScopeFormatting.FillText(this.thisCommands[ScopeCommand.SetChannelOffset], moved), cancellationToken);
            return true;
        }

        // ###########################################################################################
        // Channel 1's 0 V set to `volts` from the middle, as far as it may go (ZeroPosition.Within) - as an automatic run starts (owner
        // request, 2026-12-04). Nothing sent for a channel with no scale, as for a step. Whether it was sent.
        // ###########################################################################################
        public async Task<bool> SetZeroAsync(double volts, CancellationToken cancellationToken)
        {
            if (!this.thisCommands.Has(ScopeCommand.SetChannelOffset))
            {
                return false;
            }

            double scale = VirtualScopeReader.Number(await this.Ask(ScopeCommand.QueryVoltsDiv, cancellationToken), "volts per division");

            if (ZeroPosition.Within(volts, scale) is not double within)
            {
                return false;
            }

            await this.SendAllAsync(
                ScopeFormatting.FillText(this.thisCommands[ScopeCommand.SetChannelOffset], within.ToString("0.######", CultureInfo.InvariantCulture)),
                cancellationToken);
            return true;
        }

        // ###########################################################################################
        // Sets the waveform reader to the screen's points, a byte each, and returns the settings that put it back.
        // ###########################################################################################
        public async Task<IReadOnlyList<ScopeSetting>> PrepareAsync(CancellationToken cancellationToken)
        {
            string source = await this.Ask(ScopeCommand.QueryWaveformSource, cancellationToken);
            string mode = await this.Ask(ScopeCommand.QueryWaveformMode, cancellationToken);
            string format = await this.Ask(ScopeCommand.QueryWaveformFormat, cancellationToken);

            await this.SendAllAsync(this.thisCommands[ScopeCommand.WaveformFromScreen], cancellationToken);
            await this.SendAllAsync(this.thisCommands[ScopeCommand.WaveformAsBytes], cancellationToken);

            return
            [
                this.thisCommands.Setting(ScopeCommand.SetWaveformSource, ScopeCommand.QueryWaveformSource, source),
                this.thisCommands.Setting(ScopeCommand.SetWaveformMode, ScopeCommand.QueryWaveformMode, mode),
                this.thisCommands.Setting(ScopeCommand.SetWaveformFormat, ScopeCommand.QueryWaveformFormat, format),
            ];
        }

        // ###########################################################################################
        // The points of every channel shown - and the settings read again first when asked, or never read yet.
        // ###########################################################################################
        public async Task<VirtualScopeFrame> ReadFrameAsync(bool readSettings, CancellationToken cancellationToken)
        {
            if (readSettings || this.thisSettings == null)
            {
                this.thisSettings = await this.ReadSettingsAsync(cancellationToken);
            }

            var channels = new List<VirtualScopeChannel>();
            foreach (VirtualScopeChannelSettings channel in this.thisSettings.Channels)
            {
                await this.ReadFromChannel1Async(cancellationToken);
                byte[] raw = await this.thisScope.QueryBinaryBlockAsync(this.thisCommands[ScopeCommand.QueryWaveformData], cancellationToken);
                if (!ScopePayloadParser.TryExtractBinaryPayload(raw, out byte[] codes))
                {
                    throw new InvalidOperationException($"Channel {channel.Number}'s points could not be read");
                }

                channels.Add(new VirtualScopeChannel(channel, codes, channel.Preamble.VoltsOf(codes)));
            }

            return new VirtualScopeFrame(this.thisSettings, channels);
        }

        private async Task<VirtualScopeSettings> ReadSettingsAsync(CancellationToken cancellationToken)
        {
            double secondsPerDivision = VirtualScopeReader.Number(await this.Ask(ScopeCommand.QueryTimeDiv, cancellationToken), "time per division");
            double timeOffset = VirtualScopeReader.Number(await this.Ask(ScopeCommand.QueryTimeOffset, cancellationToken), "time offset");
            double sampleRate = VirtualScopeReader.Number(await this.Ask(ScopeCommand.QuerySampleRate, cancellationToken), "sample rate");

            // What it triggers on, and on which channel - CRT reads channel 1 alone. A pulse's readings the model lacks leave it its mode alone.
            string triggerMode = await this.Ask(ScopeCommand.QueryTriggerMode, cancellationToken);
            string triggerSource = string.Empty;
            string triggerSlope = string.Empty;
            double? triggerLevel = null;
            PulseTrigger? pulse = null;
            if (ScopeTriggerTypes.IsEdgeMode(triggerMode))
            {
                triggerSource = await this.Ask(ScopeCommand.QueryEdgeTriggerSource, cancellationToken);
                triggerLevel = VirtualScopeReader.Number(await this.Ask(ScopeCommand.QueryTriggerLevel, cancellationToken), "trigger level");
                triggerSlope = await this.Ask(ScopeCommand.QueryTriggerEdge, cancellationToken);
            }
            else if (ScopeTriggerTypes.IsPulseMode(triggerMode) && this.thisCommands.Has(ScopeCommand.QueryPulseTrigger))
            {
                // A pulse wider or narrower than a width - its slope the pulse's end, where it triggers; one between two widths is none
                // CRT sets, and is said as its mode alone.
                string when = await this.Ask(ScopeCommand.QueryPulseTrigger, cancellationToken);
                if (RigolPulseWhen.Read(when) is (bool high, bool longer)
                    && (longer ? ScopeCommand.QueryPulseWidthLonger : ScopeCommand.QueryPulseWidthShorter) is var widthReading
                    && this.thisCommands.Has(widthReading))
                {
                    triggerSource = this.thisCommands.Has(ScopeCommand.QueryPulseTriggerSource)
                        ? await this.Ask(ScopeCommand.QueryPulseTriggerSource, cancellationToken)
                        : string.Empty;
                    triggerLevel = this.thisCommands.Has(ScopeCommand.QueryPulseTriggerLevel)
                        ? VirtualScopeReader.Number(await this.Ask(ScopeCommand.QueryPulseTriggerLevel, cancellationToken), "trigger level")
                        : null;
                    double width = VirtualScopeReader.Number(await this.Ask(widthReading, cancellationToken), "pulse width");
                    pulse = new PulseTrigger(high, longer, width);
                    triggerSlope = high ? TriggerEdges.Falling : TriggerEdges.Rising;
                }
            }

            string triggerStatus = await this.Ask(ScopeCommand.QueryActiveTrigger, cancellationToken);

            var channels = new List<VirtualScopeChannelSettings>();
            string shown = await this.Ask(ScopeCommand.QueryChannelShown, cancellationToken);
            if (shown.ToUpperInvariant() is "1" or "ON")
            {
                double voltsPerDivision = VirtualScopeReader.Number(await this.Ask(ScopeCommand.QueryVoltsDiv, cancellationToken), "volts per division");
                double offset = VirtualScopeReader.Number(await this.Ask(ScopeCommand.QueryChannelOffset, cancellationToken), "channel offset");
                string coupling = this.thisCommands.Has(ScopeCommand.QueryChannelCoupling)
                    ? await this.Ask(ScopeCommand.QueryChannelCoupling, cancellationToken)
                    : string.Empty;

                await this.ReadFromChannel1Async(cancellationToken);
                WaveformPreamble preamble = await this.ReadScaleAsync(secondsPerDivision, cancellationToken);

                channels.Add(new VirtualScopeChannelSettings(1, voltsPerDivision, offset, coupling, preamble));
            }

            double? counted = this.thisCounter is null ? null : await this.thisCounter.ReadAsync(this.thisScope, this.thisCommands, cancellationToken);

            return new VirtualScopeSettings(
                secondsPerDivision, timeOffset, sampleRate, triggerMode, triggerSource, triggerLevel, triggerSlope, triggerStatus, channels, counted,
                this.thisDivisionsDown, pulse);
        }

        // ###########################################################################################
        // CHANNEL 1'S SCALE, AS OF THE TIME PER DIVISION JUST READ (measured on the owner's DS2202A, 2026-12-11: set from 20 ms back to 50 us
        // a division, it answered 50 us for its time per division at once and, one time in two, the 20 ms screen's time step in its preamble
        // for some 0.1 s more). A round reads the settings right after it sets the oscilloscope back and then every 4 s, so the next pin's
        // live screen was judged as 280 ms long - U28's pin 3 of a C64 250425, touched right after pin 2's capture at 20 ms/div, went to the
        // detail capture two times in three where it wanted 20 ms at once. So a scale whose screen is another number of
        // divisions wide than the last one read - its points by their time step, over the time per division - is asked for again, a moment
        // later, until it agrees; for ScaleSettlesWithin at most, and then taken as it is, its width the one from then on (an oscilloscope
        // whose screen truly changed). The first scale read is taken as it is.
        // ###########################################################################################
        private async Task<WaveformPreamble> ReadScaleAsync(double secondsPerDivision, CancellationToken cancellationToken)
        {
            Stopwatch? asked = null;

            while (true)
            {
                string answer = await this.Ask(ScopeCommand.QueryWaveformPreamble, cancellationToken);
                WaveformPreamble preamble = WaveformPreamble.TryParse(answer)
                    ?? throw new InvalidOperationException($"Channel 1's scale could not be read: \"{answer}\"");
                double across = preamble.XIncrement * preamble.Points / secondsPerDivision;

                if (!double.IsFinite(across) || !(across > 0))
                {
                    return preamble;
                }

                asked ??= Stopwatch.StartNew();

                if (this.thisDivisionsAcross is not double known || Math.Abs(across / known - 1) <= SameWidth || asked.Elapsed >= this.ScaleSettlesWithin)
                {
                    this.thisDivisionsAcross = across;
                    return preamble;
                }

                await Task.Delay(ScaleAskedAgainAfter, cancellationToken);
            }
        }

        // ###########################################################################################
        // WHAT IT TRIGGERS ON, SET (owner request, 2026-12-04: "the 3 trigger types should be moved to there, and also be something that can be
        // set by the scope. Can you help me find the SCPI command for my scope?"): an edge of channel 1 rising or falling, or a pulse of it by its
        // width - by the model's commands (ScopeTriggerTypes). Channel 1 the source, by the model's "Edge trigger on channel 1" or "Pulse
        // trigger on channel 1", after the type - a type names none. Its level goes along where it is known, as the edge's and the pulse's are
        // each a level of the oscilloscope's own; nothing at all is sent for a width of nothing, nor for a type the model has no command for.
        // Whether it was sent - what the keys step the edge's level from follows it (code review, 2026-12-07; TabOscilloscope.SetTriggerAsync).
        // ###########################################################################################
        public async Task<bool> SetTriggerAsync(string edge, PulseTrigger? pulse, double? level, CancellationToken cancellationToken)
        {
            if (pulse is { Seconds: var seconds } && (!(seconds > 0) || !double.IsFinite(seconds)))
            {
                return false;
            }

            var wanted = new ScopeTrigger(edge, pulse);
            string type = this.thisCommands[ScopeTriggerTypes.CommandOf(wanted)];
            if (type.Length == 0)
            {
                return false;
            }

            await this.SendAllAsync(pulse is { } width ? ScopeFormatting.FillValue(type, width.Seconds) : type, cancellationToken);
            await this.SendAllAsync(
                this.thisCommands[pulse is null ? ScopeCommand.EdgeTriggerOnChannel1 : ScopeCommand.PulseTriggerOnChannel1], cancellationToken);

            string setLevel = this.thisCommands[pulse is null ? ScopeCommand.SetTriggerLevel : ScopeCommand.SetPulseTriggerLevel];
            if (level is double volts && setLevel.Length > 0)
            {
                await this.SendAllAsync(ScopeFormatting.FillValue(setLevel, volts), cancellationToken);
            }

            return true;
        }

        // Each command of a value on its own (ScopeFormatting.SplitCommands) - nothing for an empty one.
        private async Task SendAllAsync(string text, CancellationToken cancellationToken)
        {
            foreach (string command in ScopeFormatting.SplitCommands(text))
            {
                await this.thisScope.SendAsync(command, cancellationToken);
            }
        }

        private async Task ReadFromChannel1Async(CancellationToken cancellationToken)
        {
            if (!this.thisReadsChannel1)
            {
                await this.SendAllAsync(this.thisCommands[ScopeCommand.WaveformFromChannel1], cancellationToken);
                this.thisReadsChannel1 = true;
            }
        }

        private async Task<string> Ask(ScopeCommand query, CancellationToken cancellationToken) =>
            (await this.thisScope.QueryLineAsync(this.thisCommands[query], cancellationToken)).Trim();

        private static double Number(string answer, string what) =>
            double.TryParse(answer, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) && double.IsFinite(value)
                ? value
                : throw new InvalidOperationException($"The oscilloscope's {what} could not be read: \"{answer}\"");
    }

    public sealed record VirtualScopeChannelSettings(
        int Number, double VoltsPerDivision, double Offset, string Coupling, WaveformPreamble Preamble);

    public sealed record VirtualScopeSettings(
        double SecondsPerDivision,
        double TimeOffset,
        double SampleRate,
        string TriggerMode,
        string TriggerSource,
        double? TriggerLevel,
        string TriggerSlope,
        string TriggerStatus,
        IReadOnlyList<VirtualScopeChannelSettings> Channels,
        double? CounterHertz = null,
        int DivisionsDown = Geometry.VirtualScopeGeometry.VerticalDivisions,
        PulseTrigger? Pulse = null);

    // ###########################################################################################
    // The answer to "Read pulse trigger" (Rigol's ":TRIGger:PULSe:WHEN?") read as a pulse of CRT's (PulseTrigger) - positive pulses wider
    // ("PGReater") or narrower ("PLESs"), negative ones the same ("NGReater", "NLESs"), the words Rigol's commands set them by
    // (RigolDsCommands). One between two widths ("PGLess", "NGLess") is none CRT sets.
    // ###########################################################################################
    public static class RigolPulseWhen
    {
        // High, and longer - null for one between two widths, or a word that is none.
        public static (bool High, bool Longer)? Read(string answer) => answer.Trim().ToUpperInvariant() switch
        {
            "PGR" or "PGREATER" => (true, true),
            "PLES" or "PLESS" => (true, false),
            "NGR" or "NGREATER" => (false, true),
            "NLES" or "NLESS" => (false, false),
            _ => null,
        };
    }

    // A channel's points as the oscilloscope sent them, and in volts.
    public sealed record VirtualScopeChannel(VirtualScopeChannelSettings Settings, byte[] Codes, double[] Volts);

    public sealed record VirtualScopeFrame(VirtualScopeSettings Settings, IReadOnlyList<VirtualScopeChannel> Channels)
    {
        // ###########################################################################################
        // Whether the oscilloscope sent the very points of `earlier` again - the same channels, byte for byte. Read more
        // often than it takes new traces, it does: no new trace, nothing new to draw.
        // ###########################################################################################
        public bool HasSamePointsAs(VirtualScopeFrame? earlier)
        {
            if (earlier == null || earlier.Channels.Count != this.Channels.Count)
            {
                return false;
            }

            for (int i = 0; i < this.Channels.Count; i++)
            {
                if (this.Channels[i].Settings.Number != earlier.Channels[i].Settings.Number
                    || !this.Channels[i].Codes.AsSpan().SequenceEqual(earlier.Channels[i].Codes))
                {
                    return false;
                }
            }

            return true;
        }
    }
}
