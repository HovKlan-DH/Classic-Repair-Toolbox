using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// BaselineSettingWords - what the oscilloscope says it is set to, written as a baseline stores it (owner decision, 2026-11-18:
// the settings read back are what the baseline stores). The spellings are the published data's, counted on the converted trees
// that day: "50us", "500ns", "1ms", "1V", "500mV", "1.5V", "0.75V".
// ###########################################################################################
public sealed class BaselineSettingWordsTests
{
    [Theory]
    [InlineData(5e-05, "50us")]
    [InlineData(1e-06, "1us")]
    [InlineData(5e-07, "500ns")]
    [InlineData(0.001, "1ms")]
    [InlineData(0.002, "2ms")]
    [InlineData(1.0, "1s")]
    [InlineData(10.0, "10s")]
    // A scope's answer a hair off its step is the step - never "1000us" for a millisecond.
    [InlineData(4.9999999999e-05, "50us")]
    [InlineData(0.000999999999999, "1ms")]
    [InlineData(2.5e-05, "25us")]
    public void A_time_per_division_is_written_in_the_largest_unit_it_is_one_of(double seconds, string expected)
    {
        Assert.Equal(expected, BaselineSettingWords.TimeDiv(seconds));
    }

    [Theory]
    [InlineData(1.0, "1V")]
    [InlineData(2.0, "2V")]
    [InlineData(0.5, "500mV")]
    [InlineData(0.02, "20mV")]
    [InlineData(1.25, "1.25V")]
    public void A_volts_per_division_is_written_in_volts_or_millivolts(double volts, string expected)
    {
        Assert.Equal(expected, BaselineSettingWords.VoltsDiv(volts));
    }

    // A trigger level is always in volts, as every published one is - below a volt, at 0 and below it too.
    [Theory]
    [InlineData(1.5, "1.5V")]
    [InlineData(0.75, "0.75V")]
    [InlineData(1.2000000001, "1.2V")]
    [InlineData(0.0, "0V")]
    [InlineData(-0.0001, "0V")]
    [InlineData(-0.25, "-0.25V")]
    public void A_trigger_level_is_always_in_volts(double volts, string expected)
    {
        Assert.Equal(expected, BaselineSettingWords.TriggerLevel(volts));
    }

    // ###########################################################################################
    // SCPI'S "NOT A NUMBER" (9.91E+37) AND ITS OVERRANGE (9.9E+37) ARE NO SETTING (code review, 2026-11-22: an oscilloscope answering
    // so for a setting that does not apply had a 38-digit number stored on the baseline) - nor is a value no oscilloscope's setting
    // reaches. Each is "not answered", so the baseline keeps what it had; the largest real ones are still settings.
    // ###########################################################################################
    [Theory]
    [InlineData(9.9e37)]
    [InlineData(9.91e37)]
    [InlineData(-9.9e37)]
    public void SCPIs_not_a_number_is_no_setting(double answer)
    {
        Assert.Null(BaselineSettingWords.TimeDiv(answer));
        Assert.Null(BaselineSettingWords.VoltsDiv(answer));
        Assert.Null(BaselineSettingWords.TriggerLevel(answer));
    }

    [Fact]
    public void A_value_no_setting_reaches_is_none_and_the_largest_real_ones_are_settings()
    {
        Assert.Null(BaselineSettingWords.TimeDiv(5000));
        Assert.Null(BaselineSettingWords.VoltsDiv(50000));
        Assert.Null(BaselineSettingWords.TriggerLevel(-500000));

        Assert.Equal("1000s", BaselineSettingWords.TimeDiv(1000));
        Assert.Equal("10000V", BaselineSettingWords.VoltsDiv(10000));
        Assert.Equal("100000V", BaselineSettingWords.TriggerLevel(100000));
    }

    // A value the oscilloscope did not answer - or one no setting can be - is none, so the baseline keeps what it had.
    [Fact]
    public void A_value_not_answered_or_impossible_is_none()
    {
        Assert.Null(BaselineSettingWords.TimeDiv(null));
        Assert.Null(BaselineSettingWords.TimeDiv(0));
        Assert.Null(BaselineSettingWords.TimeDiv(-1e-6));
        Assert.Null(BaselineSettingWords.TimeDiv(double.NaN));
        Assert.Null(BaselineSettingWords.VoltsDiv(null));
        Assert.Null(BaselineSettingWords.VoltsDiv(double.PositiveInfinity));
        Assert.Null(BaselineSettingWords.TriggerLevel(null));
        Assert.Null(BaselineSettingWords.TriggerLevel(double.NaN));
    }

    // ###########################################################################################
    // The baseline a capture makes - ONE rule for what the window shows before it is accepted and what goes into the draft (code
    // review, 2026-11-21: shown as "All regions", put in PAL): a baseline it had keeps every value but its image and the settings the
    // oscilloscope said; a new one is the pin's, named, in the machine state and in the region a new baseline goes in.
    // ###########################################################################################
    [Fact]
    public void A_capture_makes_its_baseline_or_a_new_one_in_the_region_new_baselines_go_in()
    {
        var settings = new ScopeSettingsReading(0.0001, null, 0.8);
        var had = new Handlers.DataHandling.ComponentImageEntry
        {
            BoardLabel = "U27", Region = "NTSC", Pin = "3", Name = "1Y", File = "old.png", Note = "**Ringing**",
            TimeDiv = "1us", VoltsDiv = "1V", TriggerLevelVolts = "1.5V", MachineState = "READY", ExpectedOscilloscopeReading = "Pulsing",
        };

        Handlers.DataHandling.ComponentImageEntry again = BaselineSettingWords.Captured(had, settings, "new.png", "9", "X", "Running", "PAL");
        Assert.Equal(
            ("U27", "NTSC", "3", "1Y", "new.png", "**Ringing**", "100us", "1V", "0.8V", "READY", "Pulsing"),
            (again.BoardLabel, again.Region, again.Pin, again.Name, again.File, again.Note, again.TimeDiv, again.VoltsDiv, again.TriggerLevelVolts, again.MachineState, again.ExpectedOscilloscopeReading));

        Handlers.DataHandling.ComponentImageEntry added = BaselineSettingWords.Captured(null, settings, "new.png", "5", "2A", " Running ", "PAL");
        Assert.Equal(
            ("PAL", "5", "2A", "new.png", "100us", "", "0.8V", "Running"),
            (added.Region, added.Pin, added.Name, added.File, added.TimeDiv, added.VoltsDiv, added.TriggerLevelVolts, added.MachineState));

        // The view chosen for its picture before it was accepted - of that capture alone: captured again it is of another.
        Handlers.DataHandling.ComponentImageEntry viewed =
            BaselineSettingWords.Captured(had, settings, "", "9", "X", "", "", "new.crtrec", null, "timeDiv=1E-06; voltsDiv=1");
        Assert.Equal(("new.crtrec", "timeDiv=1E-06; voltsDiv=1"), (viewed.Recording, viewed.ThumbnailView));
        Assert.Empty(BaselineSettingWords.Captured(viewed, settings, "", "9", "X", "", "", "newer.crtrec").ThumbnailView);

        // A deep capture: its recording, and no image - a screen captured over a recording: its image, and no recording.
        Handlers.DataHandling.ComponentImageEntry deep = BaselineSettingWords.Captured(had, settings, "new.png", "9", "X", "Running", "PAL", "new.crtrec");
        Assert.Equal(("", "new.crtrec", "100us", "**Ringing**"), (deep.File, deep.Recording, deep.TimeDiv, deep.Note));
        Handlers.DataHandling.ComponentImageEntry screen = BaselineSettingWords.Captured(deep, settings, "screen.png", "9", "X", "Running", "PAL");
        Assert.Equal(("screen.png", ""), (screen.File, screen.Recording));
    }

    // What the pin reads as, where the baseline says nothing: a reading typed is never replaced (owner decision, 2026-12-01) - but by a
    // clock's frequency, measured here and now (owner request, 2026-12-03: "show the frequency in the "Expected reading"").
    [Theory]
    [InlineData("", "High", "High")]
    [InlineData("  ", "1.02272 MHz", "1.02272 MHz")]
    [InlineData("Pulsing, 4 us high", "High", "Pulsing, 4 us high")]
    [InlineData("Pulsing", "985.257 kHz", "985.257 kHz")]
    [InlineData("985.261 kHz", "985.257 kHz", "985.257 kHz")]
    [InlineData("985.261 kHz", "Pulsing", "985.261 kHz")]
    [InlineData("", "", "")]
    [InlineData("Low", null, "Low")]
    public void A_captures_reading_fills_in_an_empty_expected_reading_and_a_clocks_is_its_frequency(string typed, string? read, string reading)
    {
        var had = new Handlers.DataHandling.ComponentImageEntry { Pin = "3", File = "old.png", ExpectedOscilloscopeReading = typed };
        var settings = new ScopeSettingsReading(0.0001, null, 0.8);

        Handlers.DataHandling.ComponentImageEntry captured = BaselineSettingWords.Captured(had, settings, "", "3", "1Y", "", "", "new.crtrec", read);

        Assert.Equal(reading, captured.ExpectedOscilloscopeReading);
        Assert.Equal(("new.crtrec", "100us"), (captured.Recording, captured.TimeDiv));
        Assert.Equal(read ?? "", BaselineSettingWords.Captured(null, settings, "", "3", "1Y", "", "", "new.crtrec", read).ExpectedOscilloscopeReading);
    }
}
