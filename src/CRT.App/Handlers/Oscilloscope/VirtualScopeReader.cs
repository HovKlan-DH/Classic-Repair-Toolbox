using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading;
using System.Threading.Tasks;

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
    // Rigol's commands only (DS1000Z, DS2000A and their MSO kin), and CHANNEL 1 ONLY (owner decision, 2026-11-30: "Do not use
    // channel 2 - I do not use that ... And CRT does not for now need to support that") - nothing is asked of another
    // channel: the DS2202A, its channel 2 switched off, answered 0 V/div for its scale, and its network port hung on that
    // value sent back. Only the waveform reader is set - its points of the screen, a byte each - and PrepareAsync hands
    // back what puts it as it was. Never a format argument to anything: the DS2202A's firmware 00.03.06 hung its network
    // port on ":DISPLAY:DATA? ON,OFF,PNG" until it was switched off.
    // ###########################################################################################
    public sealed class VirtualScopeReader
    {
        public const int Channels = 1;

        private readonly IScopeClient thisScope;
        private VirtualScopeSettings? thisSettings;

        // The channel the waveform reader reads now, 0 while not known - switched only when another is read.
        private int thisSourceChannel;

        public VirtualScopeReader(IScopeClient scope) => this.thisScope = scope;

        // The settings last read, null before the first reading.
        public VirtualScopeSettings? Settings => this.thisSettings;

        // ###########################################################################################
        // The trigger's status now - "TD" triggered, "AUTO" running on its own, "WAIT", "RUN", "STOP" - asked at every
        // reading while a capture waits for the probe (ProbeTouch).
        // ###########################################################################################
        public Task<string> ReadTriggerStatusAsync(CancellationToken cancellationToken) =>
            this.Ask(":TRIGger:STATus?", cancellationToken);

        // ###########################################################################################
        // Sets the waveform reader to the screen's points, a byte each, and returns the commands that put it back.
        // ###########################################################################################
        public async Task<IReadOnlyList<string>> PrepareAsync(CancellationToken cancellationToken)
        {
            string source = await this.thisScope.QueryLineAsync(":WAVeform:SOURce?", cancellationToken);
            string mode = await this.thisScope.QueryLineAsync(":WAVeform:MODE?", cancellationToken);
            string format = await this.thisScope.QueryLineAsync(":WAVeform:FORMat?", cancellationToken);

            await this.thisScope.SendAsync(":WAVeform:MODE NORMal", cancellationToken);
            await this.thisScope.SendAsync(":WAVeform:FORMat BYTE", cancellationToken);

            return [":WAVeform:SOURce " + source, ":WAVeform:MODE " + mode, ":WAVeform:FORMat " + format];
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
                await this.ReadFromChannelAsync(channel.Number, cancellationToken);
                byte[] raw = await this.thisScope.QueryBinaryBlockAsync(":WAVeform:DATA?", cancellationToken);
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
            double secondsPerDivision = VirtualScopeReader.Number(await this.Ask(":TIMebase:SCALe?", cancellationToken), "time per division");
            double timeOffset = VirtualScopeReader.Number(await this.Ask(":TIMebase:OFFSet?", cancellationToken), "time offset");
            double sampleRate = VirtualScopeReader.Number(await this.Ask(":ACQuire:SRATe?", cancellationToken), "sample rate");

            string triggerMode = await this.Ask(":TRIGger:MODE?", cancellationToken);
            string triggerSource = string.Empty;
            string triggerSlope = string.Empty;
            double? triggerLevel = null;
            if (string.Equals(triggerMode, "EDGE", StringComparison.OrdinalIgnoreCase))
            {
                triggerSource = await this.Ask(":TRIGger:EDGe:SOURce?", cancellationToken);
                triggerLevel = VirtualScopeReader.Number(await this.Ask(":TRIGger:EDGe:LEVel?", cancellationToken), "trigger level");
                triggerSlope = await this.Ask(":TRIGger:EDGe:SLOPe?", cancellationToken);
            }

            string triggerStatus = await this.Ask(":TRIGger:STATus?", cancellationToken);

            var channels = new List<VirtualScopeChannelSettings>();
            for (int number = 1; number <= VirtualScopeReader.Channels; number++)
            {
                string shown = await this.Ask($":CHANnel{number}:DISPlay?", cancellationToken);
                if (shown is not ("1" or "ON"))
                {
                    continue;
                }

                double voltsPerDivision = VirtualScopeReader.Number(await this.Ask($":CHANnel{number}:SCALe?", cancellationToken), "volts per division");
                double offset = VirtualScopeReader.Number(await this.Ask($":CHANnel{number}:OFFSet?", cancellationToken), "channel offset");
                string coupling = await this.Ask($":CHANnel{number}:COUPling?", cancellationToken);

                await this.ReadFromChannelAsync(number, cancellationToken);
                string preambleAnswer = await this.Ask(":WAVeform:PREamble?", cancellationToken);
                WaveformPreamble preamble = WaveformPreamble.TryParse(preambleAnswer)
                    ?? throw new InvalidOperationException($"Channel {number}'s scale could not be read: \"{preambleAnswer}\"");

                channels.Add(new VirtualScopeChannelSettings(number, voltsPerDivision, offset, coupling, preamble));
            }

            return new VirtualScopeSettings(
                secondsPerDivision, timeOffset, sampleRate, triggerMode, triggerSource, triggerLevel, triggerSlope, triggerStatus, channels);
        }

        private async Task ReadFromChannelAsync(int number, CancellationToken cancellationToken)
        {
            if (this.thisSourceChannel != number)
            {
                await this.thisScope.SendAsync($":WAVeform:SOURce CHANnel{number}", cancellationToken);
                this.thisSourceChannel = number;
            }
        }

        private async Task<string> Ask(string query, CancellationToken cancellationToken) =>
            (await this.thisScope.QueryLineAsync(query, cancellationToken)).Trim();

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
        IReadOnlyList<VirtualScopeChannelSettings> Channels);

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
