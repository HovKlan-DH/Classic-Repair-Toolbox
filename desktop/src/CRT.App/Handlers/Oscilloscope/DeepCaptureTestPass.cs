using System;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json.Serialization;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // "TEST DEEP CAPTURE" PASSED ON A MODEL, AS THIS COMPUTER KEEPS IT (owner request, 2026-12-05: "use the speed value from the test,
    // that should be mandatory to pass, before "Deep capture" can be run"; asked, "Read speed + X-axis"; UserSettings, by the model's
    // name): what it measured - the divisions across the screen and the read speed, which are no values of a model - and the model's
    // values as they were tested, as a checksum. A deep capture is offered on a model only while its values are still those
    // (MeasuredFor): any value changed - a box in "Edit my model", a published model updated - is tested again. A rename keeps it.
    // ###########################################################################################
    public sealed record DeepCaptureTestPass(
        [property: JsonPropertyName("valuesSha256")] string ValuesSha256,
        [property: JsonPropertyName("screenDivisions")] int ScreenDivisions,
        [property: JsonPropertyName("readBytesPerSecond")] double ReadBytesPerSecond,
        [property: JsonPropertyName("passedUtc")] string PassedUtc)
    {
        // The pass of `model`, measured as `measured`, now.
        public static DeepCaptureTestPass Of(MainDocument.OscilloscopeRow model, DeepCaptureMeasured measured, DateTime utc)
        {
            ArgumentNullException.ThrowIfNull(measured);

            return new DeepCaptureTestPass(
                DeepCaptureTestPass.ValuesSha256Of(model),
                measured.ScreenDivisions,
                measured.ReadBytesPerSecond,
                utc.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture));
        }

        // What it measured, while `model`'s values are those it was tested with - null when any changed since, or what was kept
        // cannot be what a test measures.
        public DeepCaptureMeasured? MeasuredFor(MainDocument.OscilloscopeRow model) =>
            string.Equals(this.ValuesSha256, DeepCaptureTestPass.ValuesSha256Of(model), StringComparison.Ordinal)
            && this.ScreenDivisions is >= 4 and <= 30 && this.ReadBytesPerSecond > 0 && double.IsFinite(this.ReadBytesPerSecond)
                ? new DeepCaptureMeasured(this.ScreenDivisions, this.ReadBytesPerSecond)
                : null;

        // A checksum of every value of `model` but its name - each "name=value" on a line of its own, in the names' order.
        public static string ValuesSha256Of(MainDocument.OscilloscopeRow model)
        {
            ArgumentNullException.ThrowIfNull(model);

            string values = string.Join(
                "\n",
                OscilloscopeModelValues.Of(model)
                    .OrderBy(value => value.Key, StringComparer.Ordinal)
                    .Select(value => $"{value.Key}={value.Value}"));
            return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(values))).ToLowerInvariant();
        }
    }
}
