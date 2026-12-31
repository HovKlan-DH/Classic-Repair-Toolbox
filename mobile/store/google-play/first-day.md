# The Android phone's first day

What to do when the Samsung Galaxy A17 5G arrives, in this order. It can be returned within 14 days, so do it in the
first week. Write down what is not as it says here - "fine" needs no note.

**Before unpacking:** is it new and sealed, and does the box say SM-A176B?

## 1. Set it up (about 20 minutes)

- [x] Start it on Wi-Fi, without a SIM card, with your Google account.
- [x] **Do not update it yet.** Note its Android version: Settings > About phone > Software information. Android 17 could
      not be tried in the emulator, so the app is tried first on what the phone comes with, then again after the update.
      Read over the cable on 2026-12-30: Android 16, One UI 8.5, security patch of 2026-07-05.
- [x] Allow installing from the Mac: Settings > Security and privacy > **Auto Blocker** > off.
- [x] Open the developer settings: Settings > About phone > Software information > tap **Build number** seven times.
- [x] Settings > Developer options > **USB debugging** > on.
- [x] Connect it to the Mac with a cable that carries data. The phone asks "Allow USB debugging?" - choose to always
      allow this computer.

**From here you can write to Claude: "the Android phone is on the cable".** Claude then installs the app and does part 2.

## 2. What Claude does over the cable

- [x] Sees the phone: `~/Library/Android/sdk/platform-tools/adb devices` lists it as "device", not "unauthorized".
- [x] Builds and installs **"CRT Dev"** - a Release build, so it runs at the speed people will get, beside the one from
      Google Play later. As on the iPhone, it **sends usage statistics** to the live server:

  ```sh
  dotnet build src/CRT.Mobile.Android/CRT.Mobile.Android.csproj -c Release -p:RuntimeIdentifier=android-arm64 \
    -p:ApplicationId=dk.classic_repair_toolbox.crt.dev
  adb install -r src/CRT.Mobile.Android/bin/Release/net10.0-android/android-arm64/dk.classic_repair_toolbox.crt.dev-Signed.apk
  adb shell am start -S -n dk.classic_repair_toolbox.crt.dev/dk.classic_repair_toolbox.crt.MainActivity
  ```

- [x] Measures it against the emulator's numbers of 2026-12-29 (the phone's: 2026-12-30, on Android 16):

  | | Emulator on the Mac | The phone |
  |---|---|---|
  | Start, first page shown | 0.6 - 0.9 s | 2.0 - 2.3 s, with the start screen after 0.4 - 0.6 (2.7 - 3.8 before the change below) |
  | Dragging the largest schematic (ZX Spectrum > "Schematics") | 61 frames a second | 61 frames a second, 427 of 431 frames on time |
  | Memory with that schematic open | about 300 MB | 530 - 770 MB |
  | Memory after leaving it ten times | 227 MB, not growing | 240 - 470 MB, up and down (once 706 just after leaving), not growing over 19 times |

  **The start was the one to improve, and is** (2026-12-30): the whole app is compiled ahead of time, not only a part of
  it, and the app file grew from 17.5 to 24.7 MB. How to time a start: `adb logcat -d | grep "Fully drawn"`.

- [ ] Reads the phone's log for crashes and errors while you do part 3.

## 3. What only you can feel and see (about 30 minutes)

| | Do this | It should |
|---|---|---|
| **Start** | Tap "CRT Dev" | Show the iPhone's start screen - the monitor, "Classic Repair Toolbox" and the version - in the phone's light or dark mode, then fade into the list. No flash of another color |
| **Icon** | Look at the home screen; then turn on color palette icons (long-press the home screen > Wallpaper and style) | Show the monitor whole, not cut, on dark blue as on the iPhone; then in one color, still a monitor |
| **Pinch** | Open Commodore 64 > 250407 > Board layout; pinch in and out | Zoom where your fingers are, without jumps |
| **Drag** | Zoomed in, drag slowly, then flick | Follow the finger. A flick must not leave the page |
| **Double-tap** | Double-tap a chip | Zoom in on it |
| **Tap** | Tap U7, then a small part such as a resistor | Choose the one under the finger |
| **Trace** | Same board > "Bottom (replica)": tap a copper trace | Highlight the whole net, on the other pictures too |
| **Panel** | Drag the component's panel up and down; leave and open another component | Follow the finger, and keep its height |
| **Pictures** | Swipe the row of baselines sideways; tap one; swipe to the next | Not go back a page by mistake |
| **Click and vibration** | Settings: turn on each; tap a button and a component. Then with the phone on silent | Be felt and heard once a tap, never twice. On silent there is no click |
| **Pull to refresh** | Pull the first list down | One small vibration, then the spinner |
| **Back** | With the phone's three buttons: back, from three pages in. Then turn on swipe gestures (Settings > Display > Navigation bar) and swipe from the left **and** the right edge | One page at a time. From the first page the app goes away, and comes back where it was |
| **Turn sideways** | Turn auto rotate on; turn the phone on a schematic, and back | The schematic fills the screen, clear of the camera hole; upright again, the panel is back |
| **PDF** | U7 > "Datasheet for 6510" | Open in a PDF app under that name. If the phone has none, the app says so |
| **Links** | Tap a link in About | Open the browser; back leads to the app |
| **Feedback** | "Send feedback": write "test from the A17" and send it. Then write another, press Send and go back at once | The keyboard hides nothing you need, and the mail arrives with "Samsung SM-A176B" and the Android version. Going back while it sends only goes back - the second mail may or may not come |
| **Keep screen on** | Tap the cup; wait longer than the screen timeout. Then tap it off and wait again | Stay lit; then go dark |
| **Dark mode** | Turn the phone's dark mode on while the app is open, in the quick settings. Then in the app's Settings: Light, then System | Turn the whole app, the bars at the top and bottom too, and the buttons on them can be seen - over a schematic turned sideways as well. System is the phone's own again at once |
| **Wi-Fi only** | Settings in the app: "Download over Wi-Fi only" on. In the phone's Wi-Fi settings mark your network as metered (its cogwheel > View more > Metered network). Open the board list. Then set it back | Say that updates wait for Wi-Fi |
| **No connection** | Airplane mode on: open a board seen before, then one never opened | The first opens; the second says it cannot be fetched, in plain words |
| **Large text** | The phone's largest font size (Settings > Display > Font size and style) | Nothing changes in the app: its text keeps its own sizes, as on the iPhone. Note whether the smallest lines can be read |
| **Bright light** | At the workbench | Pin numbers and thin traces can be read; note what cannot |
| **A working day** | Leave the app open, use other apps, come back after hours | Come back to the same page, or start again cleanly |

## 4. Then update the phone

- [x] Settings > Software update > Download and install, until there is no more. Note the version: Android 17,
      One UI 9, security patch of 2026-12-05 (updated 2026-12-30).
- [x] Claude's part 2 again, the same evening - nothing is worse than on Android 16, and no crash: first page after
      2.0 - 2.1 s; the largest schematic dragged at 61 frames a second, 429 of 432 on time; 530 - 780 MB with it open,
      370 - 590 after leaving it, not growing over 9 times. Also seen right: the start screen, light and dark; dark mode
      turned on while the app is open; a schematic turned sideways and back; the back button; a PDF opened and left.
- [x] By hand on the new Android, beside the iPhone: **pinch, drag and flick, double-tap, the swipe
      back from the left edge, turning sideways** - "feels the same" (2026-12-31).
- [x] **Click and vibration**, heard and felt in the last build of 2026-12-31: before that day neither the click nor the vibration did
      anything on this phone. The click is heard now, and not on silent. Vibrations of 20 and 45 ms were not felt; it is
      now 70 ms, where the phone's motion sensor sees the motor's full kick, and is felt.
- [ ] The rest of part 3, the phone's own swipe gestures in place of its three buttons too.

## 5. If the Google Play account is made by then

- [ ] Install **Google Play Console** on the phone and do its check of the phone (`release.md`, step 1). A new personal
      account needs it, and only a real phone will do.
- [ ] The internal test on it (`release.md`, step 9).

## Afterwards

- What was wrong becomes a list, worst first, to be fixed before the first upload.
- "Not tried" in `../../CLAUDE.md`'s "Android" is brought up to date, with the phone's numbers from part 2.
- USB debugging and Auto Blocker can be put back when the phone is not used for testing.
