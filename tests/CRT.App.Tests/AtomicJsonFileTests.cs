using System.Text;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// AtomicJsonFile.WriteText - the settings, a worklog's index.json, a device's, the receipts.
//
// *** THE TEMPORARY FILE REACHES THE DISK BEFORE IT IS SWAPPED IN (code review, 2026-12-07). *** It was written with
// File.WriteAllText and swapped over the real file at once: a power cut in the moment after could leave the real file
// empty, its contents still in the disk's cache. It is flushed to the disk first now. A power cut cannot be made in a
// test, so these pin down what the write must still do: the same bytes as File.WriteAllText wrote (UTF-8, no byte order
// mark), over a file there before and into a new one alike, and no temporary file left.
// ###########################################################################################
public sealed class AtomicJsonFileTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public void Dispose() => this.thisWorkspace.Dispose();

    [Fact]
    public void A_new_file_holds_the_text_as_UTF8_without_a_byte_order_mark()
    {
        string path = this.thisWorkspace.Path_("settings.json");

        Assert.True(AtomicJsonFile.WriteText(path, """{"name":"Søren æøå"}""", "settings"));

        Assert.Equal(new UTF8Encoding(false).GetBytes("""{"name":"Søren æøå"}"""), File.ReadAllBytes(path));
        Assert.False(File.Exists(path + ".tmp"));
    }

    [Fact]
    public void A_file_there_before_is_replaced_whole()
    {
        string path = this.thisWorkspace.WriteFile("index.json", new string('x', 4096));

        Assert.True(AtomicJsonFile.WriteText(path, "{}", "index"));

        Assert.Equal("{}", File.ReadAllText(path));
        Assert.False(File.Exists(path + ".tmp"));
    }
}
