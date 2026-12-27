using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// What each editor's change is called in a draft's history (DraftStepWording, CRT 4.0 step 1,
// 2026-10-25) - "Undone: [U8] deleted." on the table's status line, the draft's Undo later. The
// component, schematic or count it names is what tells two steps apart.
// ###########################################################################################
public sealed class DraftStepWordingTests
{
    [Fact]
    public void Each_editors_step_names_what_it_changed()
    {
        Assert.Equal("[U8] deleted", DraftStepWording.ComponentDeleted("U8"));
        Assert.Equal("[U8] back to its published values", DraftStepWording.ComponentReverted("U8"));
        Assert.Equal("Components marked on [Top]", DraftStepWording.ComponentsMarked("Top"));
        Assert.Equal("KiCad calibration of [Top]", DraftStepWording.Calibration("Top"));
        Assert.Equal("Schematic image [Top] deleted", DraftStepWording.SchematicRemoved("Top"));
        Assert.Equal("Schematic image [Top] renamed [Front]", DraftStepWording.SchematicRenamed("Top", "Front"));
        Assert.Equal("KiCad view of [Top]", DraftStepWording.CadName("Top"));
        Assert.Equal("KiCad view of [Top]", DraftStepWording.PicturesMatched(["Top"]));
        Assert.Equal("3 schematic images matched to KiCad views", DraftStepWording.PicturesMatched(["Top", "Bottom", "Clock"]));

        // The component pane's own sections (CRT 4.0 step 2).
        Assert.Equal("Pictures of [U8]", DraftStepWording.ComponentPictures("U8"));
        Assert.Equal("Oscilloscope baselines of [U8]", DraftStepWording.ComponentBaselines("U8"));
        Assert.Equal("Files of [U8]", DraftStepWording.ComponentFiles("U8"));
        Assert.Equal("[U9] added", DraftStepWording.ComponentAdded("U9"));
        Assert.Equal("Pins of [U8] from KiCad", DraftStepWording.ComponentPinsFromKiCad("U8"));
        Assert.Equal("1 component added from KiCad", DraftStepWording.ComponentsFromKiCad(1));
        Assert.Equal("214 components added from KiCad", DraftStepWording.ComponentsFromKiCad(214));
        Assert.Equal("1 component marked on [Top] from KiCad", DraftStepWording.ComponentsMarkedFromKiCad("Top", 1));
        Assert.Equal("42 components marked on [Top] from KiCad", DraftStepWording.ComponentsMarkedFromKiCad("Top", 42));

        // The board's own lists (slice 4a).
        Assert.Equal("The board's files", DraftStepWording.BoardFiles);
        Assert.Equal("The board's links", DraftStepWording.BoardLinks);
        Assert.Equal("Credits", DraftStepWording.Credits);
        Assert.Equal("Important KiCad signals", DraftStepWording.ImportantSignals);
        Assert.Equal("Colors of the schematic images", DraftStepWording.PictureColours);
    }

    // The deep captures' pictures made before Submit are counted - and with none made the step says what it does: the baselines'
    // names of the board's screens file taken away (code review loop, 2026-12-09: "Pictures of 0 deep captures made").
    [Fact]
    public void The_deep_capture_pictures_step_says_how_many_were_made_or_that_they_were_taken_away()
    {
        Assert.Equal("Pictures of the deep captures taken away", DraftStepWording.DeepCapturePictures(0));
        Assert.Equal("Picture of 1 deep capture made", DraftStepWording.DeepCapturePictures(1));
        Assert.Equal("Pictures of 12 deep captures made", DraftStepWording.DeepCapturePictures(12));
    }

    [Fact]
    public void Images_added_are_counted_and_read_in_the_singular_for_one()
    {
        Assert.Equal("Schematic image added", DraftStepWording.SchematicsAdded(1));
        Assert.Equal("3 schematic images added", DraftStepWording.SchematicsAdded(3));
    }

    // A step's name is read by a hobbyist on the status line: plain ASCII, no program named.
    [Fact]
    public void Every_step_name_is_plain_ASCII_and_names_no_program()
    {
        string[] names =
        [
            DraftStepWording.ComponentDeleted("U8"),
            DraftStepWording.ComponentAdded("U8"),
            DraftStepWording.ComponentReverted("U8"),
            DraftStepWording.ComponentsMarked("Top"),
            DraftStepWording.Calibration("Top"),
            DraftStepWording.SchematicsAdded(2),
            DraftStepWording.SchematicRemoved("Top"),
            DraftStepWording.SchematicRenamed("Top", "Front"),
            DraftStepWording.SchematicOrder,
            DraftStepWording.CadName("Top"),
            DraftStepWording.PicturesMatched(["Top", "Bottom"]),
            DraftStepWording.KiCadFileRemoved,
            DraftStepWording.BroughtUpToDate,
            DraftStepWording.BoardFiles,
            DraftStepWording.BoardLinks,
            DraftStepWording.Credits,
            DraftStepWording.ImportantSignals,
            DraftStepWording.PictureColours,
        ];

        Assert.All(names, name =>
        {
            Assert.All(name, character => Assert.True(character < 128, $"[{name}] is not plain ASCII"));
            Assert.DoesNotContain("Excel", name, StringComparison.Ordinal);
        });
    }
}
