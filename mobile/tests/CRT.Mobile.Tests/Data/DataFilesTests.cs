using System.Collections;
using System.Reflection;
using System.Text.Json;
using System.Text.Json.Serialization;
using CRT.Mobile.Data;

namespace CRT.Mobile.Tests.Data;

public sealed class DataFilesTests
{
    // The desktop CRT leaves a field out when it is empty; read, it is empty - never null
    // (DataFiles.cs has why the properties have setters).
    [Fact]
    public void A_field_the_file_leaves_out_reads_as_empty()
    {
        BoardFile board = JsonSerializer.Deserialize(
            """{"components":[{"boardLabel":"U1"}],"scopeBaselines":[{"pin":"2"}]}""",
            DataJson.Default.BoardFile)!;

        Assert.Empty(board.Regions);
        Assert.Empty(board.Schematics);
        Assert.Empty(board.Files);
        Assert.Equal(string.Empty, board.Components[0].Package);
        Assert.Equal(string.Empty, board.Components[0].Region);
        Assert.Equal(string.Empty, board.ScopeBaselines[0].TimeDiv);
        Assert.Equal(string.Empty, board.ScopeBaselines[0].File);

        MainFile main = JsonSerializer.Deserialize("""{"boards":[{}]}""", DataJson.Default.MainFile)!;
        Assert.Equal(string.Empty, main.Boards[0].HardwareNotes);
    }

    // Every text field of both files and of each kind of row alike: a board file whose every
    // list holds one row with nothing in it, and a main file's board the same.
    [Fact]
    public void Every_text_field_left_out_reads_as_empty_in_every_kind_of_row()
    {
        PropertyInfo[] rowLists = [.. typeof(BoardFile).GetProperties().Where(p => p.PropertyType.IsGenericType && p.PropertyType.GetGenericArguments()[0] != typeof(string))];
        string json = "{" + string.Join(",", rowLists.Select(p => $"\"{p.GetCustomAttribute<JsonPropertyNameAttribute>()!.Name}\":[{{}}]")) + "}";

        BoardFile board = JsonSerializer.Deserialize(json, DataJson.Default.BoardFile)!;
        MainFile main = JsonSerializer.Deserialize("""{"boards":[{}]}""", DataJson.Default.MainFile)!;
        object[] read = [board, main.Boards[0], .. rowLists.Select(list => ((IList)list.GetValue(board)!)[0]!)];

        Assert.Equal(14, rowLists.Length);
        Assert.Equal(13, read.Skip(2).Select(row => row.GetType()).Distinct().Count());
        Assert.All(
            read.SelectMany(row => row.GetType().GetProperties().Where(p => p.PropertyType == typeof(string)).Select(p => (Field: $"{row.GetType().Name}.{p.Name}", Value: p.GetValue(row)))),
            field => Assert.True(field.Value is "", $"{field.Field} read as [{field.Value ?? "null"}]"));
    }
}
