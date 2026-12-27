using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// The edges an edge trigger triggers on (TriggerEdges; owner request, 2026-12-03).
public sealed class TriggerEdgesTests
{
    [Theory]
    [InlineData("POS", TriggerEdges.Rising)]
    [InlineData(" positive ", TriggerEdges.Rising)]
    [InlineData("NEG", TriggerEdges.Falling)]
    [InlineData("falling", TriggerEdges.Falling)]
    [InlineData("RFAL", TriggerEdges.Either)]
    [InlineData("either", TriggerEdges.Either)]
    [InlineData("WIN", "")]
    [InlineData("", "")]
    [InlineData(null, "")]
    public void An_edge_is_known_however_it_is_spelt(string? slope, string edge) => Assert.Equal(edge, TriggerEdges.Of(slope));

    // What a recording's view keeps of it is read back as it.
    [Fact]
    public void Each_edge_has_a_word_of_its_own()
    {
        string[] edges = [TriggerEdges.Rising, TriggerEdges.Falling, TriggerEdges.Either];
        Assert.Equal(["rising", "falling", "either"], edges.Select(TriggerEdges.Word));
        Assert.All(edges, edge => Assert.Equal(edge, TriggerEdges.Of(TriggerEdges.Word(edge))));
        Assert.Empty(TriggerEdges.Word("WIN"));
    }
}
