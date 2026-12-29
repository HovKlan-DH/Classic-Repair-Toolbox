# Google Play listing - Classic Repair Toolbox for Android

Everything Play Console asks for the first version, page by page, ready to paste. The texts are in English (default
language: English (United States) - en-US). `release.md` says where each page is and in which order; the pictures are in
`pictures/`. The App Store's listing is `../listing.md`, and the two say the same: change a text in both.

Google's rules were read on 2026-12-29. The pages in Play Console may ask in other words, or ask something new - then
answer from the tables below, and add the question here.

## Create app

| Field | Value |
|---|---|
| App name (30) | Classic Repair Toolbox |
| Package name | dk.classic_repair_toolbox.crt - permanent, and never usable again if the app is deleted |
| Default language | English (United States) - en-US |
| App or game | App |
| Free or paid | Free - a free app can never be made a paid one |
| Email address for people using it | dennis@classic-repair-toolbox.dk - shown on Google Play |
| Declarations | Developer Program Policies, US export laws, Play App Signing: accept all three |

## Main store listing

**App name** (30):

> Classic Repair Toolbox

**Short description** (80):

> Schematics, components and oscilloscope baselines for classic computers

**Full description** (4000):

> Classic Repair Toolbox helps you diagnose and repair classic and vintage computers. Choose a computer and its board, open its schematics and board layouts, zoom in, and tap a component to see what it is - with its pictures, an oscilloscope baseline for each pin, datasheets and replacement parts.
>
> It is the Android companion of the free and open source Classic Repair Toolbox desktop application for Windows, Linux and macOS, and shows the same data - available for you right on the workbench, next to the board you are repairing.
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
> • On a tablet: a board's schematics side by side
> • Works offline: what you have opened stays on your phone or tablet
>
> COMPUTERS SUPPORTED
> Commodore 64, Commodore 128, Commodore VIC-20, Commodore 16, Commodore Plus/4, Amstrad CPC 664 and ZX Spectrum 16K/48K - and more as boards are added to the data.
>
> FREE AND OPEN
> No account, no ads and no tracking. The app is free software under the GNU GPL version 3, and its source code is on GitHub. Anonymous usage statistics show which boards are used - you can turn them off in Settings.
>
> Classic Repair Toolbox is an independent community project, not affiliated with or endorsed by the makers of the computers it covers.

**Pictures** (`pictures/`; how they are made is in `../../CLAUDE.md`, "Android"):

| Box | Files | Google's rule |
|---|---|---|
| App icon | `icon-512.png` | 512 x 512, PNG, at most 1 MB, a full square - Google rounds its corners |
| Feature graphic | `feature-graphic.png` | 1024 x 500, no transparency, required |
| Phone screenshots | `phone/`, in the files' order | 2 to 8; four or more in 9:16 to be recommended |
| 7-inch tablet screenshots | `tablet/`, the same files for both | optional, at least 4 |
| 10-inch tablet screenshots | `tablet/` | optional, at least 4 |
| Foldable screenshots | `foldable/` | 3 to 8: one 1:1, one 4:3 and one 10:16. **Required from April 2027** |
| Chromebook, Android XR, video | none | optional |

**Alt text** for the pictures, where it is asked for (140 each): the captions in `pictures/captions.txt`.

## Store settings

| Field | Value |
|---|---|
| Category | Tools (the App Store's is Utilities) |
| Tags | up to five, from Google's own list - pick those that fit a repair or reference tool, none that does not |
| Email | dennis@classic-repair-toolbox.dk |
| Phone | leave empty - it would be shown |
| Website | https://classic-repair-toolbox.dk/ |
| External marketing | on - Google may show the app outside Google Play |

## App content (the declarations)

| Page | Answer |
|---|---|
| Privacy policy | https://classic-repair-toolbox.dk/privacy/ - it names the Android app since 2026-12-29 |
| Ads | No, the app contains no ads |
| App access (sign-in details) | All functionality is available without special access |
| Content rating | see below |
| Target audience | **18 and over**, alone. "Restrict minor access": off. A younger group would bring rules for children's apps, and the app is made for adults repairing electronics |
| Data safety | see below |
| News app | No |
| Government app | No |
| Financial features | "My app doesn't provide any financial features" |
| Health apps | "My app doesn't provide any health features" |
| Advertising ID | No - the app has no permission for it (seen in the upload file, 2026-12-29) |

### Content rating

Your email address, then the category for apps that are neither games nor social (such as "All other app types"). Every
answer **No**: violence, fear, sexuality, gambling, language, drugs, crude humour; people cannot talk to each other or
share what they make; it does not share where you are with others; nothing is sold; it is no web browser (links open in
the phone's own browser). That gives the lowest rating (PEGI 3, Everyone).

### Data safety

**Does your app collect or share any of the required user data types?** Yes.
**Is all of the user data collected by your app encrypted in transit?** Yes (HTTPS alone).
**Which methods of account creation does your app support?** None - the app has no accounts.
**Do you provide a way for users to request that their data is deleted?** Yes - by feedback or the Support page, as the
privacy policy says.

Each type below: **collected, not shared, not processed ephemerally**.

| Google's data type | What it is here | Required or optional | Purposes |
|---|---|---|---|
| Location > **Approximate location** | The country, which the server looks up from the internet address. Google: a place "inferred, such as via IP address" must be declared | Optional - Settings turns it off | Analytics |
| Personal info > **Email address** | Given with feedback, if you want an answer | Optional | App functionality |
| App activity > **App interactions** | Each day of use and each board looked at; and the web server's log, which keeps each request with the internet address for about five weeks | **Required** - the log cannot be turned off | Analytics; Fraud prevention, security and compliance |
| App activity > **Other user-generated content** | The feedback's text | Optional | App functionality |
| App info and performance > **Diagnostics** | The Android version and kind of processor with the statistics; the phone's model and Android version with feedback | Optional | Analytics; App functionality |

Not declared, and why:

- **Device or other IDs**: the random number sent with the day's check-in is new each day, used once, and never kept by
  the server. The number on each batch of board views belongs to the batch, not to the phone.
- **Crash logs**: the app sends none. Google's own crash reports (Android vitals) are Google's, and not declared here.
- **Shared**: nothing. Boards' maintainers and the Fun facts page see totals only, which name nobody.

**The two judgement calls** - Google's page says nothing about either, so they are declared the strict way: the web
server's log (it makes "App interactions" required, where the statistics alone would be optional), and the phone's model
and Android version (as Diagnostics).

Changed whenever what the app sends changes, together with About's Privacy text, the privacy policy and the App Store's
answers (`../release.md`, "What changed, and where it goes").

## The release

**Release name:** the version and build, e.g. `1.2.0 (1)` - only you see it.

**Release notes** (500 a language; pasted with their tags):

```
<en-US>
The first version for Android phones and tablets.
</en-US>
```

## Production access (a personal account only)

Asked once the closed test has run (`release.md`, steps 12 - 13). The first part is about what happened in the test, and
can only be answered then - `testers.md` keeps the notes for it. The second can be answered now:

- **Who is it for?** People who repair and look after classic home computers from the 1980s, such as the Commodore 64
  and the ZX Spectrum - most of them as a hobby, with a multimeter or an oscilloscope on the bench.
- **What does it give them?** The schematics, board layouts and component details of a board beside the board itself,
  with a picture of the signal each pin should show. The same data as the free desktop application Classic Repair
  Toolbox, on the phone or tablet at the workbench, also without a connection.
- **Installs in the first year:** the lowest range that fits. It is a small hobby; the desktop application's own numbers
  are on https://classic-repair-toolbox.dk/funfacts/.
