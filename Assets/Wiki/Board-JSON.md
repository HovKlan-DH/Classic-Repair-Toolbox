[Wiki Home](Home) · [Data files](Explanation-of-data-files)

One board's `board.json`: everything CRT knows about the board, in one file. For reading - every
change is made in CRT, on the "Contribute" tab, which writes this file for you.

---

```
Data/Commodore/C64/250407/board.json
```

The file opens with the board's names and the date of its last change - and, on a board set to come
in regional versions, the regions in the order their buttons stand: `"regions": ["PAL", "NTSC"]`, or names of
the board's own for hardware not told apart by its video standard (`["EU", "US"]` - 1 to 20 letters, digits, spaces
and `- + / ( ) .`, each once, at most 6) - then one list per kind of data. Each list has
one entry per line, so two versions of a board compare line by line:

```json
{
  "formatVersion": 1,
  "hardwareName": "Commodore 64",
  "boardName": "250407",
  "revisionDate": "2026-October-11",
  "schematics": [
    {"name":"Board layout","imageFile":"Board Layout 250407 NTSC.png","highlightColor":"Red","highlightOpacity":"30%", ...},
    ...
  ],
  "components": [
    {"boardLabel":"C1","friendlyName":"Ceramic","technicalNameOrValue":"100nF 25V","partNumber":"251075-06","category":"Capacitor","region":"","description":""},
    ...
  ],
  ...
  "files": [
    {"name":"Board Layout 250407 NTSC.png","sha256":"829d8189...ca07","size":1006044},
    ...
  ]
}
```

## The lists

| List | One entry per | What it holds |
| --- | --- | --- |
| `schematics` | Schematic image of the board | Its name, its image file, the colors and opacities components are marked in (on the schematic image and on its thumbnail), how highlighted KiCad traces are drawn on it (this side's color and opacity, the other side's color and opacity - left out until set, and then the schematic image's highlight is used), and the KiCad view it shows (`cadName`) |
| `components` | Component | Board label (`U8`), friendly name, technical name or value, part number, category (every component needs one), region (one of the board's, or empty for every region), its other technical details (`description`) - and, from CRT 4, its package and its purpose (`purpose` - what it is there for, a note that can carry formatting as a picture's note does; left out when there is none) |
| `componentPins` | Pin of a component | Pin number, its name (`VCC`, `/RESET` - an active-low pin with `/` before it), its direction (Not connected, Input, Output, Input/output, Ground, Power, Other, Unknown) |
| `componentReplacements` | Replacement part | Its part number, whether it is a drop-in, needs changes or is an improvement, and a note: what to change, and where that is known from |
| `componentImages` | Picture of a component | A photo, a pinout, a render - with its name and a note. From CRT 4 the note of a picture or an oscilloscope baseline can carry formatting, written as text: `**bold**`, `*italic*`, `__underline__`, `~~strikethrough~~`, and `- ` starting a line for a bullet (two spaces more for each level) |
| `scopeBaselines` | Oscilloscope reading of one pin | The pin, its signal name, the reading expected, the image, the scope settings it was taken with (`timeDiv`, `voltsDiv`, `triggerLevel` - any of them may be empty), and what the machine was doing. From CRT 4.1 also its `recording`, left out when there is none: a file of the board with every point the oscilloscope measured (`Scope baseline/U1_1_PAL.crtrec`) - and its `thumbnailView`, left out as captured: which part of the recording its picture is drawn of - and its `recordingScreen`, naming the board's one file of its deep captures' screens (`Scope baseline/Deep capture screens.json`) once that file holds this capture's: its screen as its picture shows it, a few KB a capture, which CRT makes as the board is submitted, so the capture is shown as it looks where the recording is not downloaded |
| `componentFiles`, `componentLinks` | File or web page about a component | A datasheet, an article - from CRT 4, with the `region` it applies to, left out for every region |
| `boardFiles`, `boardLinks` | File or web page about the board | Service manuals, schematics, forum threads - each with a category and, from CRT 4, the `region` it applies to, left out for every region, and a `note` of one or more lines saying what it is about, which the "Resources" tab shows under it (left out when there is none) |
| `credits` | Person thanked, and a step in the board's history | What they did, their name or handle, how to reach them, the main contribution (`mainContribution` - the most important updates in a few lines, a note that can carry formatting) and the date it was published (`date`, such as `2026-November-20`, set by the server as it publishes a new credit). Credits from before CRT 4 have no date and come first, then the dated ones, oldest first; both fields are left out when there is none |
| `importantSignals` | Signal the "Schematics" tab's panel lists | Its name (`+5VDC`) and the KiCad net it is (`+5V`) |
| `highlights` | Rectangle marking a component on a schematic image | The schematic image, the board label, and `x`, `y`, `width`, `height` in the schematic image's own pixels |
| `kiCadCalibrations` | Schematic image lined up with a KiCad view | Offset, scale and mirroring that put the KiCad copper on top of the schematic image |
| `schematicRenames` | Schematic image renamed by a publish | Old name, new name, its file, the date - so your own worklogs and settings follow it |
| `files` | File of the board | The board's name for it, its SHA-256 and size |

A component on a board with regional variants can have one entry per region; everything that
belongs to one component - its pins, pictures, baselines - names it by its board label and region, and
an empty region is for every region. A board without `regions` counts as coming in PAL and NTSC when any entry says
`PAL` or `NTSC`.

Some entries need fields filled in: a component its category; a board file its category, name and file; a board link its
category, name and address; a credit what it is for and the name or handle - and, for a credit that is new or changed, its main
contribution, with what it is for (`category`) and which part of it (`subCategory`) at most 60 characters each, the name or handle 50
and the contact 100; an important signal its
name and its KiCad net; an oscilloscope baseline its pin, its signal name and its image (from CRT 4.1 a recording does instead of an image). The "Contribute" tab marks an empty one where you type it, "Overview"
lists it, and a board with one cannot be submitted until it is filled in. A link's address must be
the whole address, starting with `http://` or `https://`. A pin - of a component's pinout or of an oscilloscope
baseline - must be on the component's package: a DIP-24 has no pin 48.

## Files are named by the board

Every `file` or `imageFile` holds a name from the board's own `files` list - `Component
images/7406.png`, `Scope baseline/U1_1_PAL.png` - never a path into the data folder. The `files`
entry gives that name its checksum, and the bytes are at `Files/<first two letters>/<sha256>.<ext>`
in the data folder (see [Data files](Explanation-of-data-files)).

## What a later CRT adds is kept

Every entry keeps the fields this CRT does not know, and writes them back when the board is
changed - so data a later CRT adds survives a change made with an older one. A board file of a
higher `formatVersion` than CRT knows is not read at all: that CRT has to be updated.

## Where it came from

Before CRT 4, a board was an Excel workbook with a JSON file beside it for the coordinates. Every
published board was converted into this file without losing anything, and your own CRT 3 drafts are
converted the first time CRT 4 starts - the old draft is kept inside it, in a `.crt-pre-4.0` folder.
