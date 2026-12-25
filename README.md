# <img src="Assets/CRT-icons/PNG/CRT-icon-96.png" width="48" height="48" align="absmiddle" alt=""> Classic Repair Toolbox

_Classic Repair Toolbox_ (or _CRT_ henceforward) is a cross-platform desktop application to assist hardware enthusiasts in diagnosing, troubleshooting, and repairing vintage computers and peripherals.

The project is a direct spin-off from an older project, _Commodore Repair Toolbox_ which now resides in a faint and distant memory only. The new _Classic_ project was realized as a complete rewrite, to be able to add natively support for **Linux** and **macOS**, but also to be able to support more hardware and not focus primarily on Commodore (Amstrad, ZX Spectrum and even different hardware types etc.).

CRT is also available for **iPhone** and **iPad** - see [iPhone and iPad version](#iphone-and-ipad-version).


## What can it do?

With CRT you can easily view technical schematics, zoom, identify components, view chip pinouts, use interactive (KiCad) traces or do manual circuit tracing, test ICs with a MiniPro programmer, study datasheets, view oscilloscope images, resources and various other information, helping you diagnosing and repairing old vintage hardware. You can also keep track on your repairs via the _Workbook_ feature.

You can also improve the data from inside CRT - correct a component, add a picture or a datasheet, or add a whole new board - and send it in for everybody to use. Each contribution is reviewed by a maintainer of that board, tried out in a BETA version of the data, and then published for everybody.

It is (for now) having Commodore computers with the most documented systems, but it also has an Amstrad and a ZX Spectrum board, three Dragon 32 boards and two Dragon 64 boards (more systems will come for sure), but it can support any kind of hardware, as you can add your own data - e.g. other computers, radios, DIY electronics or whatever else you can imagine. It probably works the best, if the hardware is "simple" and have good documentation available, like schematics, and if it is something you need to revisit multiple times - then you can add the needed information yourself, and use it for easy future reference.


## Table of Contents

- [Requirements](#requirements)
- [Full documentation](#full-documentation)
- [Installation and usage](#installation-and-usage)
- [iPhone and iPad version](#iphone-and-ipad-version)
- [YouTube Quick-Help videos available](#youtube-quick-help-videos-available)
- [Noticeable mentions](#noticeable-mentions)
- [Built-in hardware and boards](#built-in-hardware-and-boards)
- [Data contributions being worked on currently](#data-contributions-being-worked-on-currently)
- [Supported oscilloscopes](#supported-oscilloscopes)
- [Help wanted](#help-wanted)
- [Contact developer](#contact-developer)
- [Screenshots](#screenshots)
- [License](#license)


## Requirements

- Operating systems supported:
  - **Windows 10** or newer (64-bit)
  - **macOS** on both **Apple Silicon** (arm64) and **Intel** (x64)
  - **Linux** (64-bit)
- Disk space needed: ~**2GB**

Note that the newest .NET LTS (Long-Term Support) is embedded in application, which means you do not need to have this installed. It also does mean that even if you have .NET installed on your computer, then it will still use the one embedded in application. Do note that it is the newest LTS at build time - it will _not_ get updated automatically and will stay as-is, until a newer version of CRT is released.


## Full documentation

Please go to the [Wiki](https://github.com/HovKlan-DH/Classic-Repair-Toolbox/wiki) to view a more comprehensive documentation, that is not suited for the project front page.


## Installation and usage

Download the newest normal (non-BETA) CRT version from [Releases](https://github.com/HovKlan-DH/Classic-Repair-Toolbox/releases), and install it. The installation folder cannot be chosen by the user and is determined by the installation process. In the "Configuration" tab you can open the folder and see where the configuration and data files are stored.

If you want the actual data stored elsewhere than default, then this can be changed via a command-line parameter, view [Commandline parameters](https://github.com/HovKlan-DH/Classic-Repair-Toolbox/wiki/Commandline-parameters).

Depending on your configuration settings, then CRT will check for newer data from its online source at application launch. It is recommended to have this enabled, as there will come many updates over time.

When a new version is released it will (per default, but can be configured) be shown to you in the application, and you can update directly from within the application.


## iPhone and iPad version

CRT is also available as a free app for **iPhone** and **iPad** on the App Store, showing the same data as the desktop application - handy right at the workbench, next to the board you are repairing. Pick a computer and its board, view its schematics and layouts, zoom in, and tap a component to see what it is - with its pictures, oscilloscope baselines for each pin, datasheets and replacement parts. On boards with KiCad data, you can tap a trace to follow it across the board.

<a href="https://apps.apple.com/app/classic-repair-toolbox/id6847533998"><img src="Assets/App-Store/Download-on-the-App-Store.svg" height="40" alt="Download on the App Store"></a>

The app is for looking things up - testing ICs, driving an oscilloscope and contributing data are done in the desktop application. It requires iOS or iPadOS 17 or newer.

The app is open source too, licensed under the GNU General Public License v3, and has its own GitHub repository: [CRT-iPhone](https://github.com/HovKlan-DH/CRT-iPhone).


## YouTube Quick-Help videos available

You can view the below _Quick Help_ videos for introduction to specific topics in CRT:

- [Short introduction](https://youtu.be/fwR018x39qg)
- [How to do manual traces](https://youtu.be/JUNXeCHsrME)
- [How to sync oscilloscope](https://youtu.be/CbTh1FFp3tU)
- [How to use component label editor](https://youtu.be/u-UkD-m4Z6o)
- [How to use interactive traces](https://youtu.be/Y55nC_gJbH4)
- [How to use workbooks](https://youtu.be/yg7CT0yrglA)


## Noticeable mentions

CRT has throughout time received some noticeable mentions from the community and others, and I have listed the ones that I know.

- 2026-February
  - [More Fun Retro](https://www.youtube.com/watch?v=RtHxzH9Cu3A&t=69s) (Lee) gave the first mentioning of **Commodore Repair Toolbox**, which sparked a lot of interest (very visible in the [Fun facts](https://classic-repair-toolbox.dk/funfacts/) graphs), and it was the inspiration to port this to a new and better cross-platform application named **Classic Repair Toolbox**. Since then the community home for CRT has been on Lee's Discord server, as he was so kind to invite me there.
- 2026-September
  - [More Fun Retro](https://www.youtube.com/watch?v=ZhOXidbrUXw&t=980s) gave another mentioning, this time on the new **Classic Repair Toolbox**.
- 2026-October
  - [Adrian's Digital Basement](https://youtu.be/NpClmSsoqO8?t=2707) met Jacek from [American Retro Shop](https://americanretro.shop/) at _VCF Midwest 21_ and Jacek gave Adrian a CRT flyer that he did print.
- 2026-November
  - CRT won the _Best Cross-Platform Port_ price for the [Avalonia Port Challenge](https://avaloniaui.net/blog/avalonia-port-challenge-winners). [Avalonia](https://avaloniaui.net/) is the cross-platform UI used in CRT (Windows, Linux and macOS), and I am truly honored that CRT has been recognized for this achievement. For sure all my work has been done because it is pure fun, and I love this is being used by the community, but it still makes me proud, that a professional company has given it a rubber stamp and approving my work.


## Built-in hardware and boards

- **Amstrad CPC 664**
  - **MC0005A**
    - Oscilloscope baseline measurements
- **Commodore Plus/4**
  - **310163**
    - Oscilloscope baseline measurements for PAL and NTSC
- **Commodore VIC-20**
  - **324003**
    - Covers _all_ components
    - Oscilloscope baseline measurements for PAL and NTSC
  - **250403** (CR)
    - Covers _all_ components
    - Oscilloscope baseline measurements for PAL and NTSC
- **Commodore 16**
  - **251789**
    - Oscilloscope baseline measurements for PAL and NTSC
- **Commodore 64**
  - **KU-14194HB**
    - Covers _all_ components
    - No oscilloscope baseline measurements - can you help?
    - Interactive (KiCad) traces and netlists
  - **250407** (long board)
    - Covers _all_ components
    - Oscilloscope baseline measurements for PAL and NTSC
    - Interactive (KiCad) traces and netlists
  - **250425** (long board)
    - Covers _all_ components
    - Oscilloscope baseline measurements for PAL and NTSC
  - **250466** (long board)
    - Covers _all_ components
    - Oscilloscope baseline measurements for PAL and NTSC
  - **250469** (short board)
    - Covers _all_ components
    - Oscilloscope baseline measurements for PAL and NTSC
    - Interactive (KiCad) traces and netlists
- **Commodore 128 and 128D**
  - **310378** (C128 and C128D, plastic cabinet)
    - Covers _all_ components
    - Oscilloscope baseline measurements for PAL and NTSC
    - Interactive (KiCad) traces and netlists
  - **250477** (C128DCR, metal cabinet)
    - Covers _all_ components
    - No oscilloscope baseline measurements yet - PAL is being worked on
    - Would appreciate help with:
      - Oscilloscope baseline for NTSC
- **Dragon 32**
  - **Mark 2**
    - Covers _all_ components
    - No oscilloscope baseline measurements yet
    - Interactive (KiCad) traces and netlists
  - **Issue 2A SECAM main board**
    - Covers _all_ components
    - No oscilloscope baseline measurements yet
    - Interactive (KiCad) traces and netlists
  - **Issue 2A SECAM power board**
    - Covers _all_ components
    - No oscilloscope baseline measurements yet
    - Interactive (KiCad) traces and netlists
- **Dragon 64**
  - **Issue 5**
    - Covers _all_ components
    - No oscilloscope baseline measurements yet
    - Interactive (KiCad) traces and netlists
  - **Issue 6**
    - Covers _all_ components
    - No oscilloscope baseline measurements yet
    - Interactive (KiCad) traces and netlists
- **ZX Spectrum 16K/48K**
  - **Issue 4B**
    - Interactive (KiCad) traces and netlists
    - Would appreciate help with:
      - Oscilloscope baseline for PAL and NTSC (not sure if they have differences for these regions?)


### Data contributions being worked on currently

Please let me know if you want to contribute with something, so it can be visualized here to avoid duplicate work.

**Commodore 128 and 128D**
  - **250477** (C128DCR, metal cabinet)
    - As soon as time allows, then I will do a full PAL oscilloscope baseline


## Supported oscilloscopes

- **Keysight**
  - InfiniiVision 2000 X
  - InfiniiVision 6000 X
  - InfiniiVision 6000L
- **Rigol**
  - DHO800
  - DHO900
  - DHO1000
  - DHO4000
  - DS1000Z
  - DS2000A
  - MSO1000Z
  - MSO2000A
- **Rohde & Schwarz**
  - MXO 4
  - RTA4000
- **Siglent**
  - SDS800X HD
  - SDS1000CML+
  - SDS1000CNL+
  - SDS1000DL+
  - SDS1000X
  - SDS1000X+
  - SDS1000X-E
  - SDS1000X HD
  - SDS1202X-E
  - SDS2000X
  - SDS2000X HD
  - SDS2000X Plus
  - SDS3000X HD
  - SDS5000X
  - SDS6000 Pro
  - SDS6000A
  - SDS6000L
  - SDS7000A
  - SHS800X
  - SHS1000X


## Help wanted

I will keep adding and enhancing data, but if this is only me providing data, then it will take many years before this will reach a "premium level" - **if ever** 😁 So, I really do hope that the community will contribute, so it quickly can become a good source of information.

Data contribution can be almost anything - tiny and trivial updates (spelling mistakes, wrong or missing technical values or alike) or it can be huge new boards, but I really would like to get a massive amount of **quality** data, for the benefit of everyone using this. The goal is that it should have (most) relevant data in one place, so it would not be required to go and lookup for other data sources, but of course it also needs to be balanced a little, not overwelming with too much data 🤔

Contributing data is very easy - make your changes in the "Contribute" tab (they are saved as a draft on your own computer as you go), and press "Submit" - that's it. You can follow how it goes under "My submissions", and you get an email when it has been reviewed.

Would you like to look after a board - reviewing and publishing what others send in for it? Then you can become a **maintainer** of that board; just get in contact (see below).

You can help specifically with these topics:
- Do you have higher-quality images of the used schematics?
- Do you have (better) datasheets or pinouts for any of the components?
- Do you see missing components in either the component list or as a highlight?
- Can you improve any data or fill in more technical details anywhere?
- Can you improve the YouTube introduction/helper videos, as I hate doing training material 😂


## Contact developer

There are several ways to get in contact with the developer:

- Direct communication via [Retro Hardware Discord](https://discord.gg/kVTtdvZtzE) channel (accept invite on page)
- CRT "Feedback" tab, or "Send feedback" in the iPhone and iPad app
- GitHub [Issues](https://github.com/HovKlan-DH/Classic-Repair-Toolbox/issues)
- Helper page, [https://classic-repair-toolbox.dk/support/](https://classic-repair-toolbox.dk/support/)


## Screenshots

Main schematics (with a component showing its direct connected traces):
<img width="900" height="539" alt="image" src="https://github.com/user-attachments/assets/c9e7a8e2-e17c-47da-aad7-dddfdb8a1775" />

Overview where a lot of component information is garthered:
<img width="900" height="539" alt="image" src="https://github.com/user-attachments/assets/4328b95c-b4ec-44e7-ae8c-4824b4023ae0" />

Resources relevant to the hardware and board:
<img width="900" height="539" alt="image" src="https://github.com/user-attachments/assets/784a279b-9522-4602-b6c5-cd3fc253a564" />

Oscilloscope configuration and test (it can auto-configure various settings per baseline image):
<img width="900" height="539" alt="image" src="https://github.com/user-attachments/assets/469866cd-94e0-4140-9eef-129eb4ab3aad" />

Configuration options:
<img width="900" height="539" alt="image" src="https://github.com/user-attachments/assets/168830f8-1f35-450a-bd0f-153d33493f41" />

One specific image from the oscilloscope baseline:
<img width="900" height="539" alt="image" src="https://github.com/user-attachments/assets/14632c12-2b88-4690-8cb8-fd20abb241ca" />

Some images can also have detailed explanation:
<img width="900" height="539" alt="image" src="https://github.com/user-attachments/assets/f0505e76-a7ce-4bb2-a854-1cccf06be372" />


## License

CRT is licensed under the **GNU General Public License v3** - see [LICENSE.txt](LICENSE.txt) for the
full license text.

Two of the libraries CRT uses are not open source: **EPPlus** (Polyform Noncommercial) and
**QuestPDF** (used under its free Community License). A GPL-3.0 exception covering them is at the
end of [LICENSE.txt](LICENSE.txt), and [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md) lists every
bundled component and what it requires. The short version: CRT is free to use, but if you fork it
for commercial use you will need your own EPPlus license, or a replacement for it.

Do note that this covers the application itself. The hardware reference data (schematics, datasheets,
component images and similar) is collected and contributed material, and the individual pieces of it
have their own origins and rights holders. For most important authors and contributors there is a link.

Apple, the Apple logo, iPhone and iPad are trademarks of Apple Inc. App Store is a service mark of Apple Inc.
