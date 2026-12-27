using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using CRT.Mobile.Data;

namespace CRT.Mobile.Tests.Shared;

// A main file and a board file shaped as the desktop CRT writes them - with fields this app does
// not read, as the real ones have, to show they are skipped.
internal static class Fixtures
{
    public const string BoardId = "Commodore/C64/250407";

    public static readonly byte[] ImageBytes = Encoding.UTF8.GetBytes("not really a PNG, but bytes with a checksum");

    public static readonly string ImageSha256 = Convert.ToHexStringLower(SHA256.HashData(Fixtures.ImageBytes));

    // The board file, read.
    // The board as the lists name it - the main file's names, which its own file writes otherwise.
    public const string BoardTitle = "Commodore 64 | 250407 (long board)";

    public static BoardFile Board() => JsonSerializer.Deserialize(Fixtures.BoardJson(), DataJson.Default.BoardFile)!;

    // A server with the board on it, and every file it names (each the same bytes, under its own
    // extension).
    public static FakeServer ServerWithBoard()
    {
        var server = new FakeServer();
        server.Put(DataTree.MainFilePath, Fixtures.MainJson());
        server.Put(DataTree.BoardFilePath(Fixtures.BoardId), Fixtures.BoardJson());

        foreach (string extension in new[] { "x.png", "x.pdf", "x.txt" })
            server.Put(DataTree.StoredFilePath(Fixtures.ImageSha256, extension), Fixtures.ImageBytes);

        return server;
    }

    public static string MainJson(int formatVersion = 1, string boardName = "250407 (long board)") => $$"""
        {
          "formatVersion": {{formatVersion}},
          "boardsRevisionDate": "2026-November-22",
          "boards": [
            {"boardId":"Commodore/C64/250407","hardwareName":"Commodore 64","boardName":"{{boardName}}","hardwareNotes":"8-pin audio/video port."},
            {"boardId":"Commodore/C64/250469","hardwareName":"","boardName":"250469 (short board)","hardwareNotes":""},
            {"boardId":"ZX Spectrum/Spectrum 16K-48K/Issue 4B","hardwareName":"ZX Spectrum 16K/48K","boardName":"Issue 4B","hardwareNotes":""}
          ],
          "oscilloscopesRevisionDate": "2026-November-22",
          "oscilloscopes": [ {"brand":"Rigol","seriesOrModel":"DS1000Z","port":"5555"} ],
          "aFieldFromALaterCrt": {"anything": true}
        }
        """;

    // The main file with a hardware put first, as one published later would be.
    public static string MainJsonWithVic20() => Fixtures.MainJson().Replace(
        "\"boards\": [",
        "\"boards\": [ {\"boardId\":\"Commodore/VIC-20/250403\",\"hardwareName\":\"VIC-20\",\"boardName\":\"250403\",\"hardwareNotes\":\"\"},",
        StringComparison.Ordinal);

    public static string BoardJson(int formatVersion = 1) => $$"""
        {
          "formatVersion": {{formatVersion}},
          "hardwareName": "Commodore 64",
          "boardName": "250407",
          "revisionDate": "2026-November-22",
          "schematics": [
            {"name":"Board layout","imageFile":"Board Layout 250407 NTSC.png","highlightColor":"Red","highlightOpacity":"30%","oppositeTraceHighlightColor":"","thumbnailHighlightColor":"Red","thumbnailHighlightOpacity":"100%","cadName":""},
            {"name":"Schematics 1 of 2","imageFile":"Schematics 1.png","highlightColor":"","highlightOpacity":"","oppositeTraceHighlightColor":"","thumbnailHighlightColor":"","thumbnailHighlightOpacity":"","cadName":""}
          ],
          "components": [
            {"boardLabel":"U7","friendlyName":"CPU","technicalNameOrValue":"6510","partNumber":"906100","category":"IC","region":"","description":"The processor.","package":"DIP-40"},
            {"boardLabel":"U19","friendlyName":"Video chip","technicalNameOrValue":"6569","partNumber":"","category":"IC","region":"PAL","description":""},
            {"boardLabel":"U19","friendlyName":"Video chip","technicalNameOrValue":"6567","partNumber":"","category":"IC","region":"NTSC","description":""}
          ],
          "componentImages": [
            {"boardLabel":"U7","region":"","pin":"","name":"Pinout","expectedOscilloscopeReading":"","file":"Component images/6510.png","note":"Pin 1 top left."},
            {"boardLabel":"U7","region":"","pin":"","name":"Drawn by the desktop only","expectedOscilloscopeReading":"","file":"","note":"","recording":"Recordings/u7.rec"}
          ],
          "scopeBaselines": [
            {"boardLabel":"U7","region":"PAL","pin":"2","name":"A0","expectedOscilloscopeReading":"Pulsing","file":"Scope baseline/U7_2_PAL.png","note":"","timeDiv":"50us","voltsDiv":"1V","triggerLevel":"1.5V","machineState":"BASIC ready"},
            {"boardLabel":"U7","region":"NTSC","pin":"2","name":"A0","expectedOscilloscopeReading":"Pulsing","file":"Scope baseline/U7_2_NTSC.png","note":"","timeDiv":"50us","voltsDiv":"1V","triggerLevel":"1.5V"},
            {"boardLabel":"u7","region":"PAL","pin":"40","name":"RES","expectedOscilloscopeReading":"HIGH","file":"Scope baseline/U7_40_PAL.png","note":"","timeDiv":"1ms","voltsDiv":"2V","triggerLevel":"2V"}
          ],
          "componentPins": [
            {"boardLabel":"U7","region":"","pin":"10","name":"A9","direction":"Output"},
            {"boardLabel":"U7","region":"","pin":"1","name":"VCC","direction":"Power"},
            {"boardLabel":"U7","region":"","pin":"2","name":"A0","direction":"Output"}
          ],
          "componentReplacements": [ {"boardLabel":"U7","region":"","partNumber":"8500","kind":"Drop-in replacement","note":"The HMOS version."} ],
          "componentFiles": [ {"boardLabel":"U7","name":"6510 datasheet","file":"Datasheets/6510.pdf"} ],
          "componentLinks": [
            {"boardLabel":"U7","name":"6510 on Wikipedia","url":"https://en.wikipedia.org/wiki/MOS_Technology_6510"},
            {"boardLabel":"U7","name":"Call the shop","url":"tel:+4512345678"}
          ],
          "boardFiles": [
            {"category":"Scope measurements","name":"How the baselines were measured","file":"Notes/scope.txt"},
            {"category":"Resources","name":"Service manual","file":"Manuals/service.pdf"}
          ],
          "highlights": [
            {"schematic":"Board layout","boardLabel":"U7","x":100,"y":200,"width":300,"height":80},
            {"schematic":"Board layout","boardLabel":"U7","x":900,"y":200,"width":40,"height":40},
            {"schematic":"Board layout","boardLabel":"U19","x":500,"y":500,"width":200,"height":100},
            {"schematic":"Schematics 1 of 2","boardLabel":"U7","x":10,"y":10,"width":50,"height":50}
          ],
          "kiCadCalibrations": [],
          "files": [
            {"name":"Board Layout 250407 NTSC.png","sha256":"{{Fixtures.ImageSha256}}","size":43},
            {"name":"Schematics 1.png","sha256":"{{Fixtures.ImageSha256}}","size":43},
            {"name":"Component images/6510.png","sha256":"{{Fixtures.ImageSha256}}","size":43},
            {"name":"Scope baseline/U7_2_PAL.png","sha256":"{{Fixtures.ImageSha256}}","size":43},
            {"name":"Scope baseline/U7_2_NTSC.png","sha256":"{{Fixtures.ImageSha256}}","size":43},
            {"name":"Scope baseline/U7_40_PAL.png","sha256":"{{Fixtures.ImageSha256}}","size":43},
            {"name":"Datasheets/6510.pdf","sha256":"{{Fixtures.ImageSha256}}","size":43},
            {"name":"Notes/scope.txt","sha256":"{{Fixtures.ImageSha256}}","size":43}
          ]
        }
        """;
}
