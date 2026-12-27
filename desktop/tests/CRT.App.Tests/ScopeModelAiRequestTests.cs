using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// "Copy a request for my AI" (ScopeModelAiRequest; owner request, 2026-12-05: "the user can instruct their AI to visit X page, to
// help fill this data"): the Wiki page to read first, as GitHub shows it and as plain text, the scope's name, and every value of the
// model by the editor's labels in its order - an empty one said so - and nothing about the person.
public sealed class ScopeModelAiRequestTests
{
    private const string Page = "https://github.com/HovKlan-DH/Classic-Repair-Toolbox/wiki/Oscilloscope-model";
    private const string PlainPage = "https://raw.githubusercontent.com/wiki/HovKlan-DH/Classic-Repair-Toolbox/Oscilloscope-model.md";

    private static MainDocument.OscilloscopeRow Model() => new()
    {
        Brand = "Siglent",
        SeriesOrModel = "SDS1104X-E",
        Port = "5025",
        Identify = "*IDN?",
    };

    [Fact]
    public void The_request_points_the_AI_at_the_page_and_names_the_scope()
    {
        string request = ScopeModelAiRequest.Of("Siglent", "SDS1104X-E", Model(), null, Page, PlainPage);

        Assert.Contains(Page, request, StringComparison.Ordinal);
        Assert.Contains(PlainPage, request, StringComparison.Ordinal);
        Assert.Contains("My oscilloscope: Siglent SDS1104X-E.", request, StringComparison.Ordinal);
        Assert.Contains("instructions for AI assistants", request, StringComparison.Ordinal);
    }

    // Every value, under its label, in the editor's order and parts - a filled one as it is, an empty one said so.
    [Fact]
    public void Every_value_is_listed_by_its_label_an_empty_one_said_so()
    {
        string request = ScopeModelAiRequest.Of("Siglent", "SDS1104X-E", Model(), null, Page, PlainPage);
        string[] lines = request.Split('\n');

        List<string> listed = lines.Where(line => line.StartsWith("- ", StringComparison.Ordinal)).ToList();
        Assert.Equal(ScopeModelFields.All.Select(field => field.Label), listed.Select(line => line[2..line.IndexOf(": ", StringComparison.Ordinal)]));

        Assert.Contains($"- {ScopeModelFields.Of(ScopeCommand.Identify).Label}: *IDN?", lines);
        Assert.Contains($"- {ScopeModelFields.Of(ScopeCommand.Stop).Label}: {ScopeModelAiRequest.NotFilledIn}", lines);
        Assert.True(
            Array.IndexOf(lines, ScopeModelFields.ScopeGroup + ":") < Array.IndexOf(lines, ScopeModelFields.DeepCaptureGroup + ":"),
            "The scope's part first, a deep capture's after it");
    }

    // A model not made yet: the name typed, and the values of the model it starts from - said so.
    [Fact]
    public void A_model_not_made_yet_lists_the_values_it_starts_from()
    {
        string request = ScopeModelAiRequest.Of(" ", "", Model(), "Siglent SDS1000X-E", Page, PlainPage);

        Assert.Contains("My oscilloscope: my oscilloscope.", request, StringComparison.Ordinal);
        Assert.Contains("the most similar model it has to start from, Siglent SDS1000X-E", request, StringComparison.Ordinal);
    }

    // Plain ASCII, as every word CRT writes - the AI reads it, and so does the person pasting it.
    [Fact]
    public void The_request_is_plain_ASCII()
    {
        Assert.All(ScopeModelAiRequest.Of("Siglent", "SDS1104X-E", Model(), "Siglent SDS1000X-E", Page, PlainPage), character => Assert.True(character < 128, $"\"{character}\""));
    }
}
