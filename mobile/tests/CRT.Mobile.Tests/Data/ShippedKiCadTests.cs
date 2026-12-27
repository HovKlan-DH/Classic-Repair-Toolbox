using System.Diagnostics;
using System.Text.Json;
using Avalonia;
using CRT.Mobile.Data;
using CRT.Mobile.KiCad;

namespace CRT.Mobile.Tests.Data;

// ###########################################################################################
// THE REAL KiCad DATA: every board the desktop CRT ships with KiCad files reads here, every
// picture that names a KiCad view finds it, and every component's traces draw on it - in the
// time a phone can spare. Read from the desktop CRT's repository beside this one, as
// ShippedDataTests; skipped when it is not there.
// ###########################################################################################
public sealed class ShippedKiCadTests
{
    private static readonly Size Picture = new(4000, 3000);

    [Fact]
    public void Every_boards_KiCad_data_reads_and_every_picture_naming_a_view_finds_it()
    {
        int boards = 0;
        int pictures = 0;

        foreach ((string path, BoardFile board, KiCadProject project) in ShippedKiCadTests.Projects())
        {
            boards++;
            Assert.NotEmpty(project.Views);

            foreach (SchematicRow schematic in board.Schematics.Where(s => s.CadName.Trim().Length > 0))
            {
                Assert.True(project.ViewFor(schematic.Name, schematic.CadName) is not null, $"{path}: [{schematic.Name}] names [{schematic.CadName}], which is none of {string.Join(", ", project.Views.Select(v => v.DisplayName))}.");
                pictures++;
            }

            foreach (KiCadCalibrationRow calibration in board.KiCadCalibrations)
            {
                SchematicRow? schematic = board.Schematics.FirstOrDefault(s => string.Equals(s.Name.Trim(), calibration.Schematic.Trim(), StringComparison.OrdinalIgnoreCase));

                if (schematic is not null)
                    Assert.True(project.ViewFor(schematic.Name, schematic.CadName) is not null, $"{path}: [{schematic.Name}] is calibrated but shows no view.");
            }

            // Told before the files are fetched: a picture showing a view fetches them, and one
            // showing none ("Board layout") does not.
            foreach (SchematicRow schematic in board.Schematics)
            {
                bool shows = project.ViewFor(schematic.Name, schematic.CadName) is not null;
                Assert.True(KiCadProject.MayShowView(board, schematic, KiCadProject.FilesOf(board)) == shows, $"{path}: [{schematic.Name}] {(shows ? "shows a view but would fetch nothing" : "shows no view but would fetch the KiCad files")}.");
            }
        }

        Assert.True(boards >= 5, $"Only {boards} boards with KiCad data.");
        Assert.True(pictures >= 5, $"Only {pictures} pictures name a KiCad view.");
    }

    // Every component on every picture of a KiCad view, and a tap on its tracks or wires -
    // timed, as the slowest is what a phone waits for.
    [Fact]
    public void Every_components_traces_draw_on_every_picture_of_its_board()
    {
        var output = TestContext.Current.TestOutputHelper;

        foreach ((string path, BoardFile board, KiCadProject project) in ShippedKiCadTests.Projects())
        {
            var labels = board.Components.Select(c => c.BoardLabel.Trim()).Where(l => l.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).ToList();

            foreach (SchematicRow schematic in board.Schematics)
            {
                if (PictureTraces.For(project, board, schematic, ShippedKiCadTests.Picture) is not { } picture)
                    continue;

                var clock = Stopwatch.StartNew();
                TimeSpan slowest = TimeSpan.Zero;
                string slowestLabel = string.Empty;
                int drawn = 0;

                foreach (string label in labels)
                {
                    TimeSpan before = clock.Elapsed;
                    TraceDrawing drawing = picture.Draw(new HashSet<string>([label], StringComparer.OrdinalIgnoreCase), new HashSet<string>());

                    if (!drawing.IsEmpty)
                        drawn++;

                    if (clock.Elapsed - before > slowest)
                        (slowest, slowestLabel) = (clock.Elapsed - before, label);
                }

                TimeSpan drawingTime = clock.Elapsed;
                List<Point> onCopper = ShippedKiCadTests.TracksOf(project, picture).Select(picture.ToImage).ToList();
                var nets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                TimeSpan whole = TimeSpan.Zero;

                foreach (Point tap in onCopper)
                {
                    string? net = picture.NetAt(tap, reach: 15);
                    Assert.True(net is not null, $"{path}: [{schematic.Name}] picks nothing at {tap}, on a track or wire.");

                    if (!nets.Add(net))
                        continue;

                    TimeSpan before = clock.Elapsed;
                    Assert.False(picture.Draw(new HashSet<string>(), new HashSet<string>([net], StringComparer.OrdinalIgnoreCase)).IsEmpty, $"{path}: [{schematic.Name}] picks {net} but draws none of it.");
                    whole = TimeSpan.FromTicks(Math.Max(whole.Ticks, (clock.Elapsed - before).Ticks));
                }

                TimeSpan tapping = clock.Elapsed - drawingTime;

                output?.WriteLine(
                    $"{Path.GetFileName(Path.GetDirectoryName(path))} [{schematic.Name}] {picture.View.DisplayName}: {drawn}/{labels.Count} components drawn in {drawingTime.TotalMilliseconds:0} ms " +
                    $"(slowest {slowestLabel} {slowest.TotalMilliseconds:0} ms); {onCopper.Count} taps and {nets.Count} nets drawn whole in {tapping.TotalMilliseconds:0} ms (slowest net {whole.TotalMilliseconds:0} ms)");

                Assert.True(drawn > 0 || !picture.View.IsPcb, $"{path}: [{schematic.Name}] draws no component's traces.");
                Assert.NotEmpty(onCopper);
            }
        }
    }

    // The middles of up to 40 tracks of named nets on the picture's side, or wires of a sheet's
    // named nets, spread over all of them - world points a tap must pick a net at.
    private static List<Point> TracksOf(KiCadProject project, PictureTraces picture)
    {
        static Point Middle(Point a, Point b) => new((a.X + b.X) / 2, (a.Y + b.Y) / 2);

        List<Point> middles = picture.View.IsPcb
            ? project.Pcbs[picture.View.Source].Segments
                .Where(s => s.Start is not null && s.End is not null && string.Equals(s.Layer?.Trim(), picture.View.Layer, StringComparison.OrdinalIgnoreCase))
                .Where(s => s.Net is { IsNoNet: false } net && net.NormalizedName.Trim().Length > 0)
                .Select(s => Middle(s.Start!.Value, s.End!.Value))
                .ToList()
            : project.SheetNetIndex[picture.View.Source].Values
                .SelectMany(wires => wires.Where(w => w.Count >= 2).Select(w => Middle(w[0], w[1])))
                .ToList();

        int step = Math.Max(1, middles.Count / 40);
        return middles.Where((_, i) => i % step == 0).Take(40).ToList();
    }

    private static IEnumerable<(string Path, BoardFile Board, KiCadProject Project)> Projects()
    {
        string folder = ShippedDataTests.RequireData();
        var output = TestContext.Current.TestOutputHelper;

        foreach (string path in Directory.GetFiles(folder, "board.json", SearchOption.AllDirectories).Order(StringComparer.Ordinal))
        {
            BoardFile board = JsonSerializer.Deserialize(File.ReadAllBytes(path), DataJson.Default.BoardFile)!;
            List<string> names = KiCadProject.FilesOf(board);

            if (names.Count == 0)
                continue;

            var files = board.Files.ToDictionary(f => f.Name, StringComparer.Ordinal);
            var clock = Stopwatch.StartNew();
            KiCadProject project = KiCadProject.Load(names.Select(name => (name, Path.Combine([folder, .. DataTree.StoredFilePath(files[name].Sha256, name).Split('/')]))).ToList());

            output?.WriteLine($"{path}: {names.Count} files read in {clock.ElapsedMilliseconds} ms - {project.Pcbs.Count} PCBs, {project.Sheets.Count} sheets");

            yield return (path, board, project);
        }
    }
}
