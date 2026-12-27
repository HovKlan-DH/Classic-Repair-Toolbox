# App Store listing - Classic Repair Toolbox for iPhone and iPad

Everything App Store Connect asks for the first version, field by field, ready to paste. The texts shown on the
App Store are in English (primary language: English (U.S.)). Screenshots: `screenshots/medium/`
(1206 x 2622), uploaded in their numbered order into the box "iPhone with Dynamic Island (medium display)", the one
App Store Connect requires (December 2026) - the first three are what most people see. They are the 6.9" pictures in
`screenshots/` (1320 x 2868) made smaller (`sips -z 2622 1206`); that box takes no 6.9" size. From version 1.1.0,
with the iPad: `screenshots/ipad/` (2064 x 2752 upright, 2752 x 2064 sideways) into the "iPad 13" display" box.
From 1.1.0 every box takes the captioned pictures made from these (`screenshots/captioned/iphone/` and
`screenshots/captioned/ipad/`; their captions and order in `screenshots/captions.txt`).
The texts below name the iPad from 1.1.0 on, the version in the App Store since 2026-12-22.

## App information

| Field | Value |
|---|---|
| Name (30) | Classic Repair Toolbox |
| Subtitle (30) | Schematics for retro computers |
| Bundle ID | dk.classic-repair-toolbox.crt |
| SKU | crt-iphone |
| Primary category | Utilities ("Værktøjer" in the Danish App Store) - from 1.1.0; 1.0.0 went out with Reference ("Håndbøger"), which the owner found wrong for a repair tool (2026-12-17) |
| Secondary category | Reference |
| Content rights | Yes, it contains third-party content - and you have the rights to show it |
| Age rating | 4+ (every answer below "None" or "No") |
| Price | Free |
| Availability | All countries and regions - iPhone and iPad only: not on Apple silicon Macs, not on Apple Vision Pro (both unticked 2026-12-17) |

## The version page (1.1.0)

**What's New in This Version** (4000, required for every update):

> • Now made for the iPad too: a board's schematics side by side, and the schematic on the whole screen when you turn the iPad sideways
> • Zoom in to the same level as in the desktop application
> • Feedback you send now tells which device and iOS version you use, so a problem is easier to find

**Promotional text** (170 - can be changed at any time, without a review), from 1.1.0's release day (owner decision,
2026-12-17):

> New: Classic Repair Toolbox now runs on the iPad - a board's schematics side by side, and the lists in a column on the big screen.

Until then, and again once the iPad is no longer news:

> Schematics, component details, oscilloscope baselines and KiCad traces for classic computers - the same data as the cross-platform Classic Repair Toolbox desktop app.

**Description** (4000):

> Classic Repair Toolbox helps you diagnose and repair classic and vintage computers. Choose a computer and its board, open its schematics and board layouts, zoom in, and tap a component to see what it is - with its pictures, an oscilloscope baseline for each pin, datasheets and replacement parts.
>
> It is the iPhone and iPad companion of the free and open source Classic Repair Toolbox desktop application for Windows, Linux and macOS, and shows the same data - available for you right on the workbench, next to the board you are repairing.
>
> WHAT YOU GET
> • Schematics, board layouts and PCB replicas of each board, with the date of their data
> • Pinch or double-tap to zoom, and drag to move around
> • Tap a component to see what it is: its type, part number and package, its pictures, files such as datasheets, links and replacement parts
> • Oscilloscope baselines: what each pin should look like on a working board, with the expected reading, time/div, volts/div and trigger level
> • KiCad traces: on boards with KiCad data, tap a trace to follow it on every schematic of the board
> • Regions such as PAL and NTSC, remembered for each board
> • Keep the screen on while a schematic is open, for working at the bench
> • Light and dark themes
> • On the iPad: a board's schematics side by side
> • Works offline: what you have opened stays on your iPhone or iPad
>
> COMPUTERS SUPPORTED
> Commodore 64, Commodore 128, Commodore VIC-20, Commodore 16, Commodore Plus/4, Amstrad CPC 664 and ZX Spectrum 16K/48K - and more as boards are added to the data.
>
> FREE AND OPEN
> No account, no ads and no tracking. The app is free software under the GNU GPL version 3, and its source code is on GitHub. Anonymous usage statistics show which boards are used - you can turn them off in Settings.
>
> Classic Repair Toolbox is an independent community project, not affiliated with or endorsed by the makers of the computers it covers.

**Keywords** (100, commas without spaces; words already in the name and subtitle count without being repeated):

> c64,commodore,vintage,oscilloscope,kicad,pcb,electronics,8-bit,zx spectrum,amstrad,vic-20,datasheet

**Support URL:** https://classic-repair-toolbox.dk/support/ - the feedback in the app, GitHub, Discord, and a form
that writes to the developer without an account (Apple's guideline 1.5 asks for an easy way to make contact)

**Marketing URL:** https://github.com/HovKlan-DH/Classic-Repair-Toolbox - the official home page, the
cross-platform application's project page on GitHub

**Privacy Policy URL:** https://classic-repair-toolbox.dk/privacy/

**Copyright:** 2026 Dennis Helligsø

**Version release:** manually (you press "Release" once it is approved) - or automatically.

## App Review information

**Sign-in required:** No.

**Contact:** Dennis Helligsø, dennis@classic-repair-toolbox.dk, and your phone number - typed into App Store
Connect only, never here: this repository is public on GitHub, and only App Review sees the field.

**Notes:**

> No sign-in is needed. The app reads published repair data from classic-repair-toolbox.dk, so its first start needs an internet connection; boards once opened also work offline.
>
> To see the main features: tap Commodore 64, then 250407 (long board), then Board layout, and tap the chip U7 (CPU 6510, left of the middle). The panel below shows its pictures, oscilloscope baselines and pins. Turned sideways, on the iPhone and the iPad alike, the schematic has the whole screen and the panel waits until the device is upright again; a swipe from the left edge goes back. For KiCad traces, open "Bottom (replica)" on the same board and tap a copper trace.
>
> Under "More" at the bottom of the first page: "Settings" - the theme, a click and vibration on taps, downloads over Wi-Fi only, the downloaded data's size with a way to delete it, and "Send anonymous usage statistics" (on at first - the daily check-in and board views described in About > Privacy and at https://classic-repair-toolbox.dk/privacy/); "Send feedback", which emails the developer; and "About".
>
> The app is the iPhone and iPad companion of the open-source desktop application Classic Repair Toolbox (https://github.com/HovKlan-DH/Classic-Repair-Toolbox) and shows the same data.
>
> "CRT", the name under the app's icon, is the short name of Classic Repair Toolbox, as the desktop application is known among its users.

## Age rating answers

Every answer "None" or "No", which gives 4+:

- Parental controls, age assurance: No
- Unrestricted web access: No - links open in Safari, outside the app
- User-generated content, messaging and chat, advertising: No
- Violence, horror, sexual content, profanity, alcohol/tobacco/drugs, mature themes: None
- Medical or wellness topics: None
- Gambling, simulated gambling, contests, loot boxes: No

## App Privacy answers

"Do you or your third-party partners collect data from this app?" **Yes**. As the app's privacy manifest
(`src/CRT.Mobile.iOS/Resources/PrivacyInfo.xcprivacy`) and the privacy page declare them:

| Data type | Used for | Linked to the user | Tracking |
|---|---|---|---|
| Usage Data > Product Interaction (the daily check-in, board views) | Analytics | No | No |
| Location > Coarse Location (the country, looked up from the address) | Analytics | No | No |
| Contact Info > Email Address (feedback, optional) | App Functionality | Yes | No |
| User Content > Customer Support (the feedback text, and from 1.1.0 the device's model and iOS version) | App Functionality | Yes | No |

The web server's access log keeps the internet address, time and path of each request (the app's downloads and its
feedback included, the statistics left out) for about five weeks, to run the server - the privacy page and About say
so. Apple's list has no data type for an internet address by itself; check whether App Store Connect's questions ask
about it when answering them.

## Elsewhere in App Store Connect

- **Export compliance:** answered by the app itself (`ITSAppUsesNonExemptEncryption` = false in Info.plist).
- **Advertising identifier (IDFA):** No.
- **Digital Services Act:** this app **non-trader** (its own App Compliance page, set 2026-12-25). The account is a
  trader's (Business; changed for another, paid app, its details "In Review" on 2026-12-25) - `release.md`, step 6.
