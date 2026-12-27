using System.Security.Cryptography;
using System.Text;
using CRT.Mobile.Data;
using CRT.Mobile.KiCad;

namespace CRT.Mobile.Tests.Shared;

// ###########################################################################################
// A SMALL KiCad PROJECT, written as KiCad 6+ writes one:
//
//   board.kicad_pcb - U1 (through-hole, at 10,10), R1 (top only, turned 90 degrees, at 30,10)
//   and C1 (top only, at 50,20). Net A0 runs on the top from U1 pin 1 to R1 pin 1, and from C1
//   through a via at 45,20 along the bottom back to U1 pin 1. GND runs from R1 pin 2 to a via
//   at 31,12 inside a bottom-side pour. U1 pin 2 is /CPU/~{RESET}, on nothing else.
//
//   main.kicad_sch - the root sheet: wire runs named by an "A0" label and a GND power symbol,
//   and a child sheet "Child sheet" (Pages/child.kicad_sch) whose CNT1 pin is wired to a "CNT"
//   label - so the child's CNT1 is CNT too.
// ###########################################################################################
internal static class KiCadFixtures
{
    public const string Pcb = """
        (kicad_pcb (version 20211014) (generator pcbnew)
          (net 0 "")
          (net 1 "GND")
          (net 2 "/CPU/~{RESET}")
          (net 3 "A0")
          (footprint "Package_DIP:DIP-4" (layer "F.Cu") (at 10 10)
            (property "Reference" "U1")
            (pad "1" thru_hole rect (at 0 0) (size 1.6 1.6) (layers "*.Cu" "*.Mask") (net 3 "A0"))
            (pad "2" thru_hole oval (at 0 2.54) (size 1.6 1.6) (layers "*.Cu" "*.Mask") (net 2 "/CPU/~{RESET}")))
          (footprint "R_0805" (layer "F.Cu") (at 30 10 90)
            (fp_text reference "R1" (at 0 0))
            (pad "1" smd rect (at 0 -1 90) (size 1 1.2) (layers "F.Cu") (net 3 "A0"))
            (pad "2" smd rect (at 0 1 90) (size 1 1.2) (layers "F.Cu") (net 1 "GND")))
          (footprint "C_0805" (layer "F.Cu") (at 50 20)
            (property "Reference" "C1")
            (pad "1" smd rect (at 0 0) (size 1 1) (layers "F.Cu") (net 3 "A0")))
          (segment (start 10 10) (end 20 10) (width 0.25) (layer "F.Cu") (net 3))
          (segment (start 20 10) (end 29 10) (width 0.25) (layer "F.Cu") (net 3))
          (segment (start 50 20) (end 45 20) (width 0.25) (layer "F.Cu") (net 3))
          (via (at 45 20) (size 0.8) (drill 0.4) (layers "F.Cu" "B.Cu") (net 3))
          (segment (start 45 20) (end 12 20) (width 0.4) (layer "B.Cu") (net 3))
          (segment (start 12 20) (end 10 10) (width 0.4) (layer "B.Cu") (net 3))
          (segment (start 31 10) (end 31 12) (width 0.25) (layer "F.Cu") (net 1))
          (via (at 31 12) (size 0.8) (drill 0.4) (layers "F.Cu" "B.Cu") (net 1))
          (zone (net 1) (net_name "GND") (layer "B.Cu")
            (polygon (pts (xy 28 11) (xy 34 11) (xy 34 14) (xy 28 14)))
            (filled_polygon (layer "B.Cu") (pts (xy 28 11) (xy 34 11) (xy 34 14) (xy 28 14))))
          (gr_text "a picture" (at 0 0)
            (data "AAAA ( ( ( \" ) \" ;not a comment"))
        )
        """;

    public const string MainSheet = """
        (kicad_sch (version 20230121) (generator eeschema)
          (lib_symbols
            (symbol "power:GND" (power) (pin_names (offset 0))
              (symbol "GND_0_1" (polyline (pts (xy 0 0) (xy 0 -1.27))))
              (symbol "GND_1_1" (pin power_in line (at 0 0 270) (length 0) hide (name "GND" (effects)) (number "1")))))
          (wire (pts (xy 10 10) (xy 20 10)))
          (wire (pts (xy 20 10) (xy 20 20)))
          (wire (pts (xy 50 50) (xy 60 50)))
          (label "A0" (at 15 10 0))
          (symbol (lib_id "power:GND") (at 55 50 0) (unit 1)
            (property "Value" "GND" (at 55 56 0)))
          (sheet (at 100 100) (size 20 20)
            (property "Sheetname" "Child sheet")
            (property "Sheetfile" "Pages/child.kicad_sch")
            (pin "CNT1" input (at 100 105 180)))
          (wire (pts (xy 100 105) (xy 90 105)))
          (label "CNT" (at 95 105 0))
        )
        """;

    public const string ChildSheet = """
        (kicad_sch (version 20230121) (generator eeschema)
          (hierarchical_label "CNT1" (shape input) (at 30 30 0))
          (wire (pts (xy 30 30) (xy 40 30)))
        )
        """;

    public static SNode Root(string text) => SExpression.Parse(new StringReader(text)).Single();

    public static KiCadPcb ReadPcb(string text = KiCadFixtures.Pcb) => KiCadPcb.Read(KiCadFixtures.Root(text), "board.kicad_pcb");

    // The project's files as a board lists them, written into `folder` - each with where it is.
    public static List<(string Name, string Path)> WriteProject(string folder)
    {
        var files = new List<(string Name, string Path)>();

        foreach ((string name, string text) in KiCadFixtures.Files())
        {
            string path = Path.Combine(folder, name.Replace('/', '_'));
            File.WriteAllText(path, text);
            files.Add((name, path));
        }

        return files;
    }

    public static KiCadProject LoadProject(string folder)
    {
        Dictionary<string, string> paths = KiCadFixtures.WriteProject(folder).ToDictionary(f => f.Name, f => f.Path);
        var board = new BoardFile();
        board.Files.AddRange(paths.Keys.Select(name => new StoredFileRow { Name = name }));

        return KiCadProject.Load(KiCadProject.FilesOf(board).Select(name => (name, paths[name])).ToList());
    }

    // The project on a server, its files listed on `board`.
    public static void PutOn(FakeServer server, BoardFile board)
    {
        foreach ((string name, string text) in KiCadFixtures.Files())
        {
            byte[] bytes = Encoding.UTF8.GetBytes(text);
            string sha = Convert.ToHexStringLower(SHA256.HashData(bytes));
            board.Files.Add(new StoredFileRow { Name = name, Sha256 = sha });
            server.Put(DataTree.StoredFilePath(sha, name), bytes);
        }
    }

    private static IEnumerable<(string Name, string Text)> Files() =>
    [
        ("KiCad data/board.kicad_pcb", KiCadFixtures.Pcb),
        ("KiCad data/main.kicad_sch", KiCadFixtures.MainSheet),
        ("KiCad data/Pages/child.kicad_sch", KiCadFixtures.ChildSheet),
    ];
}
