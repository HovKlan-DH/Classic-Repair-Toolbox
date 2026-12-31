# CLAUDE.md

## What this is

The phone and iPad version of **Classic Repair Toolbox** (CRT): pick a hardware and a board, see its schematics, zoom in, tap a
component to see what it is. It shows the same data as the desktop CRT (`../desktop`, Avalonia/.NET
10), but shares no code with it - only the data it publishes. Built with Avalonia, so one shared project serves iOS
and Android. It is the project owner's first App Store app; the Android one is begun, and in no store ("Android" below).

**It is the folder `mobile/` of the Classic-Repair-Toolbox repository since 2026-12-27** (owner request: "I only have
one project for this"; until then the repository HovKlan-DH/CRT-iPhone, whose history came along). Every path and
command here is from `mobile/`, so `cd mobile` first. The desktop CRT's rules are in `../.claude/CLAUDE.md`, and what
holds for the whole repository is there too. **No GitHub release is ever made for this app there**: the live server,
the website and the installed desktop CRTs all take the repository's newest release as the desktop CRT's.

## The iPhone leads, the Android app follows

**The two apps are kept in sync, always, and the iPhone's is in charge** (owner requests, 2026-12-30: "I want the two mobile
versions to be in sync, always making the iPhone in charge, as this is where I will do my development", and "Do make sure
the apps are identical and always use iPhone as reference as this is my goto-test").

- **A change is made and judged on the iPhone, and is not done until the Android app has it too, in the same session**:
  both apps built, what changed looked at on both side by side (simulator and emulator, or the phones), and both of the
  owner's phones given it ("On the developer's own phones" below). What cannot be done at once is said, never left out.
- **Where the two differ, the iPhone is right**, in what is shown, where, and how it moves. The iPhone app is never changed
  to suit Android without asking; what Android cannot do the iPhone's way is said to the owner, never settled in silence.
- **One version and one changelog for both** (`Directory.Build.props`, `CHANGELOG.md`), and a version goes to both stores
  once the Android app is in Google Play.
- **Every page, text and rule is in `src/CRT.Mobile/`**, so it is in both by itself. They can come apart only in the two
  small projects beside it: what a phone does for the app is a static property there which each app sets as it starts, and
  `PhonesInStepTests` fails for one only one of them sets, unless its list says why. The start screens, which are files
  of their own, are held together by `AndroidStartTests`.
- What differs, known: the phone's own things (its bars, its back button, its picker of files), what About calls the
  device, About's changelog, which begins with Android's first version, and on Android 10 and 11 the first moment of a
  start, some 0.4 s, which Android draws in the phone's light or dark mode whatever the app's theme is. Every page was
  laid beside the iPhone's on 2026-12-30.

## Layout

- `src/CRT.Mobile/` - everything shared: `Data/` (reading the published data, the phone's copy of it), `Logic/`
  (pure rules, tested without UI), `KiCad/` (a board's KiCad files read, and the traces drawn over its pictures),
  `ViewModels/`, `Views/` (one page each), `Controls/` (`ZoomImage.cs`: pinch, drag, tap; `PullToRefresh.cs`), `Themes/` (the colours and
  the styles every page shares, which `App.axaml` and the tests' app both include). No iOS, Android or desktop
  API in here.
- `src/CRT.Mobile.iOS/` - the iPhone app: starts the shared project, and opens files in Quick Look and links in
  Safari for it (`IosOpener.cs`, set as `Views/PlatformOpener.Current` - Avalonia 12.2.1's own launcher shows no
  file on iOS), and tells it whether the phone is on mobile data (`IosNetwork.cs`, iOS's "expensive" network path,
  set as `Data/MobileData.InUse`), and gives its requests iOS's handler without iOS's own HTTP cache (`IosHttp.cs`,
  set as `Data/PlatformHttp.Handler` - with that cache iOS answered the app's checks itself, with a day-old list;
  the Mac preview's and the Android app's .NET handler keeps none, so only the simulator or the phone shows it), and pauses the phone's
  Auto-Lock for it (UIKit's idle timer, set as `Views/AutoLock.Pause` in `AppDelegate`). The home-screen name, the bundle id and the build number are in its `.csproj` - the name "CRT",
  and **"CRT Dev" for the developer's own build** (`ApplicationTitle`, from the `.dev` id; owner request, 2026-12-17:
  the phone holds the App Store's, TestFlight's and the developer's app side by side) - and the
  version (`1.1.0`) in `Directory.Build.props`, which About, the launch screen and the feedback mail's subject
  show whole and the App Store gets only the numbers of (`1.1.0`, its `ApplicationDisplayVersion` - the App Store
  refuses a label; a version with a label goes no further than TestFlight). **The launch screen**
  (`Resources/LaunchScreen.xib`, owner request, 2026-12-17) shows the app's icon inside the app (the shared
  project's `Assets/CRT-icon-512.png`, bundled as `LaunchLogo.png`), its name and "Version **<version>**" (the
  version bold, two labels: one label partly bold came out empty): iOS draws it before any code runs, so the
  version is written into it, and `LaunchScreenTests` fails until it matches `Directory.Build.props`. It follows the
  phone's light or dark mode in **iOS's own system colours** - white and black, in dark mode black rather than the
  dark theme's #201C1A - because an asset catalog's named colours (the app's own, with a dark value each) never
  reached it: iOS drew their light fallback in both modes (owner request for dark mode, 2026-12-17). iOS keeps a
  light and a dark picture of it per orientation in the app's `Library/SplashBoard/Snapshots/... {DEFAULT GROUP}`,
  drawn one after another in the seconds after an install, and shows the one for the phone's mode. **So the app
  makes it follow its own Settings > Theme** (owner request, 2026-12-17: "I want the initial start screen to follow
  whatever setting is in CRT"): with Light or Dark it puts that theme's picture in both places, with System each its
  own again - at the start, after a theme is tapped and when the app goes to the background (`Views/LaunchScreen`,
  `Data/LaunchPictures`, `IosLaunchScreen`), keeping iOS's own pictures packed in `Application
  Support/CRT-Mobile/launch-screen` (about 100 KB each on an iPhone 13 mini, whose pictures are 2.9 MB). Apple
  documents none of it - seen working in iOS 26's simulator and on the owner's iPhone, 2026-12-17 - so a folder
  that looks any other way is left alone, and the start screen then follows the phone's mode. The pictures are how
  to check it: a simulator's open with `sips`; a phone's, copied with `xcrun devicectl device copy from
  --domain-type appDataContainer --source "Library/SplashBoard/Snapshots/<bundle id> - {DEFAULT GROUP}"` while it is
  unlocked, are Apple's chunked KTX ("AAPL", chunks of length, tag, data) holding ASTC 4x4 blocks that neither
  `sips` nor Metal decodes - but the `astc` chunk's first block (after a 4-byte prefix) is a flat colour, `FC FD`
  then six `FF`, whose bytes 8-15 are the corner's R, G, B, A as 16-bit numbers (the simulator's are LZFSE-packed,
  an `LZFS` chunk, whose unpacked data starts with that block). **The version must be `CHANGELOG.md`'s newest** (`ChangelogTests`): the repository's changelog, written by
  hand in the desktop CRT's form without its "Application" heading (owner request, 2026-12-18; the comment at its top
  shows it), embedded in the app and shown on About
  (`Logic/Changelog.cs` reads it, `Views/ChangelogLineTemplate.cs` draws it). **The newest version's date is its release
  day, so it is set to today as the last edit of every change to the app** (owner request, 2026-12-17) - **but a version
  already on the App Store is never changed, its date neither** (owner, 2026-12-28: "you can never change an already
  released version"), and a change then starts a new version, asked first; the app never shows
  the build number, only the version's three numbers. A Stop hook on this Mac, `.claude/hooks/changelog-date.js`
  (git-ignored, with `.claude/settings.json`), blocks the end of a turn while what is built into the app changed and
  the date is another day - not for the version on the App Store, which it reads in `store/next-version.md`'s header
  ("the version on the App Store - **1.1.0,"). The home-screen icon is **`AppIcon.icon`, an
  Icon Composer icon** whose one layer is the desktop CRT's `Assets/CRT-icons/CRT-AppStore.png` as it is (owner
  request, 2026-12-14: "the icon you should use specifically for the iPhone home icon is CRT-AppStore.png") - the
  monitor on its own dark blue, opaque, so iOS 26's clear and tinted styles turn the whole square grey or tinted,
  not the monitor alone - and `icon.json` beside it; the build flattens it for older iOS. Inside the app (the first
  page, About, the desktop preview's window) it is the desktop's `Assets/CRT-icons/PNG/CRT-icon-512.png`, drawn
  with high-quality scaling as the desktop draws it. Xcode's `ictool` draws the home-screen icon in each style
  without a phone: `"/Applications/Xcode.app/Contents/Applications/Icon
  Composer.app/Contents/Executables/ictool" src/CRT.Mobile.iOS/AppIcon.icon --export-image --output-file x.png
  --platform iOS --rendition ClearLight --width 1024 --height 1024 --scale 1` (renditions: Default, Dark,
  ClearLight, ClearDark, TintedLight, TintedDark).
- **Licensed GPL v3 with an app store permission** (`LICENSE`, owner's decision, 2026-12-11): the official
  GPL text, then a section 7 permission to pass the app on through an app store, in the desktop CRT's layout.
  Public on GitHub, its `README.md` only pointing to the repository's front page, the desktop CRT's - the
  main page (owner request, 2026-12-13) - and the App Store's badge linking to the app (owner request, 2026-12-22;
  `store/app-store-badge.svg`, Apple's "Download on the App Store" as Apple gives it, never changed, 40 px high, with
  Apple's credit line at the bottom, as is the desktop README's); `.gitignore` keeps `.claude/` and Apple signing files out. The
  app shows its licence and every shipped component's on About > Licences (`Logic/Licences.cs`, the texts in
  `src/CRT.Mobile/Licences/`, each copied from the component's own files, its header naming the version), and
  `THIRD-PARTY-NOTICES.md` lists them. **A package added or upgraded changes its text, `Licences.On` and that
  file with it** - SkiaSharp, HarfBuzzSharp and .NET too, which come with Avalonia and the SDK. `LicencesTests`
  fails for a package in `Directory.Packages.props` that is neither shown nor listed as not shipping.
- A tap's click and vibration are Avalonia's own on the iPhone (`PlatformFeedback`), which **iOS gives every Button by
  default**, and the Android app's own on Android (`TapFeedback.ByHand`, "Android" below). `MainView` sets them from
  Settings on every button and schematic (`Logic/TapFeedback.cs`), by styles put on once that name a resource: with new
  styles at each change, the tap that turned a switch gave both or nothing (2026-12-31). A new tappable control
  that should click (not a Button) calls `TapFeedback.Give` and joins that style with the class `tappable`. A list
  pulled far enough to refresh (`PullToRefresh`) gets the vibration alone, never the click - and so does text held down
  in a text box, which is Avalonia's to give on both phones, and vibrated with "Vibration" off until 2026-12-31.
- **"Keep screen on"** (owner request, 2026-12-15: "always-visible", "fast and easy to toggle", remembered for every
  schematic): a round toggle in a right corner of the schematic - the bottom upright, the top sideways, where the
  bar is gone (owner requests, 2026-12-15; sideways it was first the bottom left), what is over the picture's top
  then stopping short of it - drawn as a steaming cup, the sign Windows' PowerToys Awake and the
  "Caffeine" apps use, and green while on. On, the phone's Auto-Lock waits while a schematic, or a picture opened
  from its panel, is on the screen (`MainView.KeepsScreenOn`, `PhoneSettings.KeepScreenOn`); a tap says for 2 s
  beside it what it did ("Screen stays on", "Screen sleeps as usual"). iOS heeds it only while the app is on the
  screen.
- `src/CRT.Mobile.Desktop/` - the phone app in a phone-sized window on the Mac, for trying a change in seconds.
  Never shipped.
- `store/` - the App Store listing: `listing.md`, every App Store Connect field ready to paste (its texts within
  Apple's limits); `release.md`, the steps from Apple's approval to the App Store and for each later version (the
  paid team's certificate and profile, the `dotnet publish` that makes the .ipa, Transporter, TestFlight - **every
  upload raises the build number**, `ApplicationVersion`); and `screenshots/`, 6.9" (1320 x 2868), in upload order, with
  `screenshots/medium/` made from them for upload: App Store Connect's required iPhone box (December 2026) is
  "iPhone with Dynamic Island (medium display)", which takes 1206 x 2622 and no 6.9" size. Taken with
  `CRT_START` in an iPhone 17 Pro Max simulator set to US English (`xcrun simctl spawn <udid> defaults write -g
  AppleLocale -string en_US`, then a reboot - the Mac's Danish clock showed "09.41"), its status bar fixed with
  `xcrun simctl status_bar <udid> override --time 9:41 --batteryState charged --batteryLevel 100 --cellularMode
  active --cellularBars 4` (without the last two the signal is four dots); a component's
  baseline thumbnails need about 30 s to load the first time. The schematics zoomed in with `zoom:`
  (`...|Top (replica)|U7|zoom:3@0.3544,0.5586` - below U7, so the picture's white margin above the board stays
  out - the pins with `...|Board layout|U7|#pins|zoom:3` in the dark theme and `"sheetShare":0.6`,
  `...|Bottom (replica)|net:~{RESET}|zoom:2.4@0.715,0.4`); Settings, last, with `CRT_START="Settings"` and the
  simulator's own downloaded data counted (owner request, 2026-12-14). Installing the app again moves its data folder, so ask
  `get_app_container` again before writing its `settings.json`. Retaken when a page they show changes, then made RGB
  without an alpha channel (`swift tools/store-screenshots/flatten.swift store/screenshots/*.png`), and the medium
  ones made anew (`sips -z 2622 1206 <picture> --out store/screenshots/medium/<picture>`). **From 1.1.0 the store
  gets them with a caption** (owner decision, 2026-12-17): `tools/store-screenshots/caption.swift` draws each under a
  line saying what it shows, on the desktop's dark background, its texts and the upload order in
  `store/screenshots/captions.txt` (moving a line rearranges the pictures) - `swift tools/store-screenshots/caption.swift
  store/screenshots/captions.txt store/screenshots store/screenshots/captioned/iphone 1206 2622`, and the iPad's from
  `store/screenshots/ipad` into `captioned/ipad` at 2064 2752; made again whenever a screenshot, a caption or the
  order changes. The iPad's are taken in the iPad Pro 13-inch (M5) simulator (its screenshots are the store's
  2064 x 2752) set to **Full Screen Apps** (its own Settings > Multitasking & Gestures): windowed, iPadOS draws a
  resize handle in the corner and the app's name in the status bar. The same eight `CRT_START`s and settings as the
  iPhone's, into `store/screenshots/ipad/<number>-<name>.png`, then flattened; with the simulator's Settings app
  closed first, or the status bar shows a link back to it. Its status bar shows the date too, so a set is taken on one
  day, and a page retaken on a later one gets the status bar of its own old picture: the top 66 pixel rows copied over
  the new one's (2026-12-18, the first page's; `--time` with an ISO date shows the wrong weekday, "Sun Dec 17" for a
  Thursday). The **iPhone Duo**'s the same way in its simulator, with
  `xcrun simctl io <udid> screenshot --display=primary` for the outer display (1398 x 2034, the simulator starts
  folded) and `--display=primary-1` for the inner one (once unfolded in DeviceHub - `screenConfig power off` on the
  outer display does not unfold it), into `store/screenshots/duo-outer/` and `duo-inner/`. **Unfolded, the inner
  display is wide** (2853 x 2007, seen 2026-12-17; the app's own turn upright, `CRT_LANDSCAPE=<seconds>`, does not
  stand it up), so the schematic pages there follow the sideways rule: the schematic alone, no bar, no panel - kept
  so on purpose, folded the outer display shows the panel - and the store gets the outer display's set only (owner
  decision, 2026-12-17).
  Google Play's own listing is `store/google-play/` ("Android" below).
- **Every change the App Store must hear about goes into `store/next-version.md` as it is made** (owner request,
  2026-12-15, after the first submission: "be sure that you now catch all changes and where I need to update what in
  the AppStore for the next version") - what changed and where in App Store Connect it goes, by `release.md`'s
  table "What changed, and where it goes": a page a screenshot shows, a feature the description or review notes
  name, what is sent to a server (App Privacy, the privacy manifest, About's Privacy, the website's policy), a new
  permission, the minimum iOS, a computer added to the data, Apple's own new rules. The reply that makes such a change
  says it was added there. At release, that file and `release.md`'s "Each later version" are the checklist.
- `tests/CRT.Mobile.Tests/` - xunit v3, like the desktop CRT's tests. A test that needs real controls runs them on
  Avalonia's headless platform through `Shared/UiTest.cs`, and `Shared/Touch.cs` puts real touches on the window
  (Avalonia's own touch device: hit testing, capture, gesture recognisers, tap counting), since the desktop preview's
  mouse never meets touch-only behaviour - such as NavigationPage's swipe-back, which takes any finger that moves
  sideways unless the control it lands on calls `PreventGestureRecognition()` (on the image viewer `MainView` turns
  it off), or the touch device counting a quick swipe after a tap as a double tap. Move a test's finger in small
  steps, as a hand does: a 20-pt jump got past the swipe-back that a phone's 2-pt steps meet. Tap a button with
  `Touch.Tap`: a button clicks only when the renderer finds it under the finger, and the headless platform draws
  nothing until asked. The headless platform "decodes" any bytes into a 1x1 bitmap, so a test wanting a picture to
  fail fails its download. The tests' app includes the real `Themes/`: with a page's `DynamicResource` colours
  missing, a touch on the image viewer's bar landed on the page behind it. The headless font is smaller than the
  phone's (a 14-pt line is 11 pt high), so text cut off by a too-small box shows only on the phone.
- **The first page has no navigation bar** (owner's choice of three demos, 2026-12-15): a card with the app's icon
  (84 pt) and, beside it, its name on one line (made smaller to fit, never wrapped: about 19 pt on a 375-pt
  iPhone), "Repair data for classic computers" and how many computers and boards the list holds
  (`HardwareListViewModel.Counts`), **fixed at the top** - loading, a notice and the pull's spinner show under it;
  then the hardware under a "Computers" heading, in a card, each row ending in ›, and **"More" as a section of its
  own: Settings, "Send feedback" and About**, rows like a computer's without text under them (owner requests,
  2026-12-15, after a gear in a bar, on the name's line and on its own line were tried: no gear button; then About and the
  feedback moved here from Settings, under a heading for all three), each with an icon before its title (owner's
  choice of three styles, 2026-12-18: lines in the muted text's colour - a gear, a speech bubble, an info sign, drawn
  for this app, so no licence: `SettingsIcon`, `FeedbackIcon` and `AboutIcon` in `Themes/Resources.axaml`,
  `Path.rowIcon`). A hardware's boards are listed the same way, under "Boards" - the card is `Border.listCard` in
  `Themes/Styles.axaml`. The page keeps below the status bar by Avalonia's safe area, and moves the card right of an
  iPad's window controls itself.
- A control in a page's `NavigationPage.TopCommandBar` ("Clear") sits in the navigation bar, outside the
  page, and does not inherit the page's DataContext - the page's code-behind hands it over. The bar is 48 pt with
  4 above and below (`NavigationPageTopBarMargin` in `Themes/Resources.axaml`), and a Button clips its text -
  "Clear" with 10 pt above and below was cut off on the phone when it had 32. **A tap on the bar beside its
  buttons goes back** (`MainView`), so a button there takes the bar's whole height and reaches its edge, as "Clear"
  does (`Height="48" Margin="0,-4,-8,-4"`): 30 pt high and 8 pt short of the edge, a finger just off it went back.
- **Every page's `Header` is its view model**, which `MainView.PageTitle` draws: the `Title`, and over it, smaller,
  the `Subtitle` - the board the page is on, as the lists named it (the board's own file names 9 of 14 boards
  otherwise: "250407" for "250407 (long board)"), passed down from the board page.
- **Every page further in is pushed** (`INavigator.OpenAsync`), under the same bar - the feedback too (owner
  request, 2026-12-14: "identical to the About, so it has that same header"; it was a sheet sliding up over the
  app, with its own Cancel and Send at its top). Its Send is a button in the page, the desktop's green "Accept"
  button (`Button.accept`, its `Button_Ok_*` colours), and the page shrinks to what the keyboard leaves
  (`InputPaneAwareDecorator`), so Send can be scrolled to on a small iPhone. The back arrow - or the swipe from the
  screen's left edge, the only place Avalonia's swipe-back starts - leaves it, and stops a send still going; what
  was written and not sent is there again when the page is opened again while the app runs
  (`PhoneSettings.FeedbackDraft`, never written to the file).
- **On an iPad (iPadOS 26 and later) a window's top-left corner holds its window controls** (the three dots), which
  covered the back arrow, the first page's icon and the feedback sheet's Cancel (found 2026-12-13). Their width is
  UIKit's horizontally adapted safe area minus the plain one (`src/CRT.Mobile.iOS/IosWindowControls.cs`, handed to
  the shared project as `Views/WindowControls.Width`; 66 pt on an iPad Air 11"), and **an iPhone's is 0 because
  the device's model is asked first**: an iPhone's rounded screen corners adapt the safe area too (18 pt upright on
  an iPhone 17 Pro Max, which pushed every bar's title and back arrow right until 2026-12-14), and the app, made
  for the iPhone alone up to 1.0.0, had the phone idiom on an iPad as well. An iPad's own corners count a little
  (9.5 pt upright on a 13" iPad Pro, 66 sideways, measured 2026-12-16). `MainView`
  moves the navigation bar's row right by it (the row's margin: on iOS Avalonia sets the bar's own padding to the
  safe area). The pages without a bar keep clear of them themselves: the first page's title card
  (`HardwareListPage.ClearWindowControls`), and what is over the schematic's picture turned sideways
  (`SchematicPage.PlaceOverPicture`). Seen in the iPad Air
  11-inch simulator, which opens the app in a window.
- **The iPad, from version 1.1.0** (owner request, 2026-12-16: "What will it take to have this released for iPads
  also?"; `Info.plist`'s `UIDeviceFamily` 1 and 2, every orientation on the iPad, no `UIRequiresFullScreen` - so
  windows of any size). Every rule goes by the window's size, never the device (`Logic/WideScreen.cs`, which an
  iPhone never meets): the list and text pages keep to a **column 672 pt wide in the middle** (`.column` in
  `Themes/Styles.axaml`, on what each page's ScrollViewer holds, which keeps the whole width; the first page's
  title card in `HardwareListPage.ClearWindowControls`); and **a board's schematics side by side**, as many a row as
  fit at 320 pt (`Controls/TileGrid.cs`; one on an iPhone upright, two sideways). **The schematic turned sideways
  keeps the phone's whole-screen rule on an iPad too** (below; owner request, 2026-12-16: "I still want to see only
  the schematic image, and not the component info. In this mode it is more focused on the schematic image") - the
  component panel beside the schematic, with the bar kept, was built first and taken out. The simulator cannot
  turn an iPad: `CRT_LANDSCAPE` turns it only with `UIRequiresFullScreen` set in `Info.plist` for the try (and
  taken out again) - iPadOS refuses a windowed app's own turn ("The current windowing mode does not allow for
  programmatic changes to interface orientation"). A copy of the built simulator app is enough, so `Info.plist` stays
  as it is: `plutil -replace UIRequiresFullScreen -bool YES <copy>.app/Info.plist`, then `codesign -f -s - <copy>.app`.
  **A page that shows or hides its bar calls `MainView.ShareSafeArea`** (2026-12-18): Avalonia leaves the safe area's
  top with the bar that went, and the schematic sideways had "Keep screen on" over the iPad's battery. **Turned
  so, iOS gave a 13" iPad a safe area 10 pt high at the top under a status bar 32 pt high** (2026-12-16), and every
  bar's subtitle was drawn under the status bar's date: the iOS app adds the difference to the safe area
  (`src/CRT.Mobile.iOS/IosStatusBar.cs`, UIKit's `AdditionalSafeAreaInsets`, handed to the shared project as
  `Views/StatusBar.KeepBelow`, which `MainView` calls when the window turns or changes size). Whether a real iPad
  turned by hand does the same is not known - only the simulator was seen.

## The data is the desktop CRT's public API

The app reads `https://classic-repair-toolbox.dk/app-data-v4/Data/`: the main file, `<board id>/board.json`, and
every file under `Files/<ab>/<sha256>.<ext>`. `Data/DataTree.cs` mirrors the desktop CRT's
`../shared/src/CRT.Data/DataTreeLayout.cs`, and `Data/DataFiles.cs` reads only the fields of its `MainDocument` and
`BoardDocument` that a page shows - unknown fields are skipped, so the desktop side can add freely. A **higher
`formatVersion`** is refused with "update the app" (`DataTooNewException`), as the desktop CRT does - even when
the rest no longer reads as this format; a file without one (`{}`, an error's JSON) is not the data, and the saved
copy is shown instead.

- When the desktop CRT changes `DataTreeLayout`'s rules, a field this app reads, or a reading rule mirrored here
  (`HardwareGroups` = `MainFileListing.Rows`, `HighlightStyle` = `RectGeometry.ParseColorOrDefault`/
  `ParseOpacityOrDefault` with the Schematics tab's defaults, `ComponentContent` = the component popup's rules -
  `ComponentPopupContent`, `ComponentPaneEdits`, `ComponentVocabulary`, `ComponentImageQueries`, `BoardRegions.Of`,
  `ScopeMeasurementFiles`; its header lists which; and `KiCad/` = the desktop's raw KiCad reading and tracing -
  `KiCadRawFileScanner`, `KiCadRawProjectLoader`, `KiCadSExpressionTokens`, `KiCadNetNames`, `KiCadProjectLoader`'s
  net index with `KiCadSheetNetAliases`, `KiCadNetGraphBuilder` with `PolygonGeometry`, `KiCadFootprintMarks`' world
  bounds and calibration, `TraceColours`, the Schematics tab's view lookup and drawing; each file's header names
  which; `RegionColours` = `RegionColors.Of` with `RegionChoice.ColorsOf`/`OwnNumberOf`; `FeedbackSender` = the
  Feedback tab's form, `CRT.Data/FeedbackContract` - its address, field names and "Success" answer;
  `UsageContract`, `BoardViewOutbox` and `UsageReporter` = the launch check-in and board views - `CheckInContract`,
  `BoardViewContract`, `BoardViewRules`, `BoardViewOutbox`, `BoardViewReporter`, `Main.BoardViews`,
  `OnlineServices.DescribeMachine`, `OnlineServices.CheckIn` and `UserSettings`' check-in day and day number;
  `CacheCleanup` = the "Delete orphan and non-used files" rule, `DataManager.DeleteOrphanAndUnusedFilesAsync` with
  `CollectAllReferencedDataFiles`; `Logic/FileSizeWording` = `Handlers/Maintainer/FileSizeWording`;
  `ZoomView.MostTimesWhole` = `AppConfig.SchematicsMaxZoom`, how far in a picture zooms), this app
  changes with it.
- **Usage statistics** (owner decision, 2026-12-11): the desktop CRT's launch check-in and its board views (a board
  page open 10 s on end with the app on the screen, pages further in included - left sooner, the ten seconds begin
  anew when the app is back), sent to the same server by `Data/UsageReporter.cs`, with a Settings
  switch that is on at first - Apple's guideline 5.1.1(ii) asks for a way to say no. Its words are the desktop's
  "Configuration" tab's - heading, switch and text (its `TabConfiguration.UsageStatisticsTextParts`; owner request,
  2026-12-14), with "checked" said as "turned on", "unchecked" as "turned off", and the text's "Fun facts" a link in
  it, as the desktop's (a tap on or near its words, `SettingsPage.axaml.cs` - Avalonia 12.2.1 has no link inline) -
  and change with them. The desktop's "Learn more" beside its check box is left out (owner request, 2026-12-15):
  Apple asks for the privacy policy in the app, which About links to, not for it. **Only a phone's Release build
  sends** (`App.UsageServer`): the desktop preview and every Debug build, the simulator's too, never do, so the
  developer's own tries are not counted. The owner's own Release build on the iPhone (`.dev`) **does send**, on
  purpose: it is how the owner tests and checks the statistics (owner decision, 2026-12-12). Turned off, the views waiting in `board-views.json` are deleted. As the
  desktop CRT 4.1 (server 23.2.0 and 23.3.0, 2026-12-12; the live server only from its patch 12.1.2, made 2026-12-18
  on this repository's branch `server-12.1.2`) the server **keeps no IP address** - the country alone,
  from a list on the server - so the check-in goes **at most once a day** (the server's day, Danish time,
  `UsageContract.DayOf`) with a random **day number** kept in the settings only until answered. Unlike the desktop,
  it is also tried each time the app comes to the screen and every 15 minutes while it stays there (2 after a try with
  no answer, and at once when turned back on), so a day that changed is checked in for: iOS keeps an app suspended for
  days (owner request, 2026-12-12). **Never while the app is off the screen** (`UsageReporter.Stop`, 2026-12-29): an
  Android phone may let it run on there, and counted days nobody opened it. A
  settings file there but unreadable keeps statistics off that run, unless it plainly says they are on. About's Privacy text says what the server keeps of each - it
  changes with anything sent, and so do the iOS app's privacy manifest
  (`src/CRT.Mobile.iOS/Resources/PrivacyInfo.xcprivacy`, which App Store Connect requires; its header says how its
  API reasons were found), the website's privacy policy (`classic-repair-toolbox.dk/privacy/`, in the website's own
  repository; the App Store asks for it in the app too, so About's privacy note links to it) and the "App Privacy"
  answers in App Store Connect.
- **The colours are the desktop CRT's** (owner request, 2026-12-11: "follow the same theme coloring as within the CRT
  application for everything"): `Themes/Resources.axaml` names and values each brush as the desktop's
  `../desktop/src/CRT.App/Main/App.axaml` does, light and dark, and `Themes/Styles.axaml` has its Fluent palette. A new page
  takes its colours from there, never a colour of its own; when the desktop changes one, this app changes with it.
- The component panel shows what the desktop's component window shows, except what needs the desktop: deep
  captures (a baseline with a recording and no picture), the pinout drawing, the KiCad net list (the traces are
  drawn on the picture instead), the IC tester, capturing. Its pictures and baselines are one strip swiped
  sideways, as the desktop's thumbnail row; a chip can have 64 baselines (about 3 MB), so a thumbnail loads only
  once the strip is scrolled near it (`ComponentPanel.WantThumbnails`).
- **KiCad traces on the phone** (`KiCad/PictureTraces.cs` has the whole rule): a picture with a KiCad view draws the
  chosen component's traces, and a tap on copper or a wire beside every component rectangle traces that net whole
  on every picture of the board until tapped again or cleared - the phone's own rule, as a finger has no hover.
  A rectangle wins over copper; a pour is never picked by a tap. The board's KiCad files (a PCB can be 45 MB) are
  fetched the first time a KiCad picture opens, after the picture itself. `ShippedKiCadTests` draws every component
  on every shipped KiCad picture and prints the times - on the Mac the first draw of a board's big ground net was
  1.5 s before `ZoneShape`'s edge grid, 70 ms after.
- The board list says each board's date (`revisionDate`, only in the board's own file), so it fetches every board's
  file behind the list, one by one - about 100 KB each as the phone downloads them, and on the phone when the
  board is opened. `DataClient` shares one download between two pages asking for the same board.
- **The main file and a board file are asked for again each time a page needs them**, with the saved copy's ETag,
  so the server answers "304 Not Modified" when nothing changed. The server's Apache adds `-gzip` to a compressed
  answer's tag and matches only the tag without it, so both are sent (`DataClient.TagsToSend`; before, every check
  downloaded the whole file). The hardware list is also asked for again when the app comes back to the screen
  (`MainView.ReturnedToScreenAsync`, from Avalonia's `IActivatableLifetime` - iOS keeps an app suspended for days)
  and when it is pulled down (`Controls/PullToRefresh.cs`; owner request, 2026-12-13), its rows made anew only when
  the list changed. **The pull is the app's own, as an iPhone's list does it** - the list following the finger with
  iOS's rubber band, a spinner filling in above it, a vibration tick and the refresh at 72 pt, the list resting under
  the spinner until done: Avalonia's `RefreshContainer` was "really not that fluent" on the phone (owner report). `xcrun simctl launch` with `SIMCTL_CHILD_CFNETWORK_DIAGNOSTICS=3`, then `xcrun
  simctl spawn <udid> log show --predicate 'process == "CRT.Mobile.iOS" AND eventMessage CONTAINS "summary for
  task"'`, shows each request's status and whether iOS's cache answered it.
- **Only what a saved board still names is kept on the phone** (owner request, 2026-12-13: the desktop's cleanup,
  "always do this clean-up, so only files mapped are being kept"): `Data/CacheCleanup.cs` keeps the main file, the
  saved file of each board it lists, and the stored files those name, and deletes the rest - 20 s after the start
  and after a main or board file came in changed (`DataClient.CleanUpSoon`). It **fails closed** (a list that will
  not read deletes nothing) and keeps anything written in the 5 minutes before a run. Settings' "Storage" shows how
  much is held (`DataClient.SavedBytes`, the desktop's size wording) and has "Delete downloaded data" (owner request,
  2026-12-14), which asks first in a popup and then empties the cache (`DataClient.DeleteAllAsync`) -
  settings.json and the board views waiting to be sent are not in it, and stay. Nothing is in the app when it is
  installed: every file comes from the server as it is first opened.
- **"Download over Wi-Fi only"** (Settings' "Data download", off at first; owner requests, 2026-12-13, and the words
  2026-12-15, with no text under it): on mobile data a saved
  main or board file is shown as it is, the server not asked (`DataClient.UpdatesWait`, the notice
  `UpdatesWaitForWifiNotice` on the hardware list and the board page); what is not on the phone yet still downloads.
  The simulator is never on mobile data - only the iPhone with Wi-Fi off shows it.
- `DataFiles.cs`' properties have setters, **never `init`**: the compiled JSON reader sets a missing init-only
  property to null, and the desktop CRT leaves many fields out when empty.
- `ShippedDataTests` reads every board in `../Assets/Data`, the data pack the desktop's installers carry.
- Keep the Avalonia packages (`Directory.Packages.props`) on the desktop CRT's version.

## Build, test, run

```sh
dotnet build CRT-Mobile.slnx                       # the iPhone and Android apps too; ../Classic-Repair-Toolbox.slnx has all but them
dotnet test tests/CRT.Mobile.Tests/CRT.Mobile.Tests.csproj
dotnet run --project src/CRT.Mobile.Desktop        # the desktop preview; mouse drag, wheel, click, Escape goes back
```

iOS simulator (`xcrun simctl list devices available` for the ids):

```sh
dotnet build src/CRT.Mobile.iOS/CRT.Mobile.iOS.csproj
xcrun simctl boot <udid>
open /Applications/Xcode.app/Contents/Applications/DeviceHub.app   # the phone's screen on the Mac (Xcode 27 has no Simulator.app)
xcrun simctl install <udid> src/CRT.Mobile.iOS/bin/Debug/net10.0-ios/iossimulator-arm64/CRT.Mobile.iOS.app
xcrun simctl launch <udid> dk.classic-repair-toolbox.crt
xcrun simctl io <udid> screenshot shot.png
```

**Debug builds open a board straight away** when `CRT_START` is set (`Views/StartShortcut.cs`) - the way to reach a
page deep in the app in the simulator, where nothing can be tapped from the command line:

```sh
SIMCTL_CHILD_CRT_START="Commodore/C64/250407|Board layout|U7" xcrun simctl launch <udid> dk.classic-repair-toolbox.crt
CRT_START="Commodore/C64/250407|Board layout|U7" dotnet run --project src/CRT.Mobile.Desktop
```

A fourth part opens a pin's baseline (`...|U7|2`), one of the component's pictures (`...|U7|Pinout`) or one of its
files (`...|U7|Datasheet for 6510`), or scrolls the panel to its pins (`...|U7|#pins`).
A third part `net:<KiCad net name>` traces that net instead, as a tap on it would
(`"Commodore/C64/250407|Bottom (replica)|net:~{RESET}"`). A part `zoom:<times>` anywhere after the schematic zooms it,
once its picture has come, to that many times the whole picture, the chosen component in the middle - or, as
`zoom:<times>@<x>,<y>`, the point at those fractions of the picture's width and height
(`"Commodore/C64/250407|Board layout|U7|zoom:3"`). `CRT_START="Settings"` and `CRT_START="About"` open those
pages, `CRT_START="Feedback"` the feedback page, and a hardware's name its list of boards (`CRT_START="Commodore 64"`).
`CRT_START="About|Privacy"` unfolds About's privacy note, scrolled into view; `CRT_START="About|Licences"` its licences, and a third
part opens one's text (`"About|Licences|.NET"`). `CRT_START="Settings|Delete"` taps "Delete downloaded data", its popup
asking first.

**`CRT_LANDSCAPE` set turns a Debug build to landscape** a second after it starts (`AppDelegate`), as turning the phone
would - the simulator has no command for it: `SIMCTL_CHILD_CRT_LANDSCAPE=1 xcrun simctl launch ...`, with or without
`CRT_START`. Every page was checked in landscape on 2026-12-13 (the app allows it on the iPhone) and none was broken;
the schematic page's own landscape view came after, as the owner asked (below).
Set to a number of seconds (`SIMCTL_CHILD_CRT_LANDSCAPE=20`), it turns the app upright again that long after the start,
to see a page come back. **Turned sideways, the schematic page has the whole screen**, on a phone and an iPad alike (owner requests, 2026-12-13, and for the iPad 2026-12-16): no
navigation bar, no hint or component panel - both back upright (`SchematicPage.FitTo`, from the window's shape, not
the page's, which the bar changes); the way back is the swipe from the left edge, whose 20 pt the picture then
leaves to it (`ZoomImage.LeavesEdgeToSwipeBack`). The picture goes edge to edge,
under iOS's safe area (62 pt at each side on an iPhone 17 Pro Max), and fills the width (`ZoomView.FillsWidth`) unless
that leaves less than two thirds of its height in view; pinched out, it is still shown whole. What is over the picture
keeps inside the safe area. A status bar may take a moment to come back after the turn, so a screenshot taken at once
can miss it.

**The app runs on iOS 17 and later** (`SupportedOSPlatformVersion` and Info.plist's `MinimumOSVersion`, kept the
same), the oldest it was seen working on: every page in the simulators "CRT iPhone SE2 iOS 17.5" and "CRT iPhone Xs
iOS 18.2" on 2026-12-13, and 1.1.0's in the iPad (10th generation) and iPad mini (6th generation) on iPadOS 17.5 on
2026-12-18. Xcode 27.2 downloads no simulator older than iOS 26 (`xcodebuild -downloadPlatform` says
"not available"); those two came as `.dmg` files from developer.apple.com/download/all, signed in (17.5 the oldest
there), installed with `xcrun simctl runtime add <dmg>`. iOS 15 and 16, where the iPhone 6s to X stop, could not be
tried, so they are left out. Lowering the minimum later needs such a try first.

The phone's copy of the data is in the app's `Library/Caches/CRT-Mobile` (`xcrun simctl get_app_container <udid>
dk.classic-repair-toolbox.crt data`); on the Mac preview, `~/Library/Caches/CRT-Mobile`. Delete it to start empty.
What the phone remembers (the component panel's height, the region chosen on each board - `boardRegions`, with
`region` the last chosen anywhere for a board never set - the Settings page's theme, click, vibration,
`updatesOnWifiOnly` and `sendUsage`, the schematic's `keepScreenOn`, `feedbackEmail`, the address feedback was last sent with, and `lastCheckInDay`, with `checkInDayNumber`
until that day's check-in is answered) is `Library/Application Support/CRT-Mobile/settings.json` - on the Mac,
`~/Library/Application Support/CRT-Mobile/settings.json`. Writing one there (`{"theme":"Dark","sheetShare":0.9}`)
is how to see the dark theme or a tall component panel in the simulator. The board views not yet sent wait beside
it, in `board-views.json`. On iOS, .NET's `LocalApplicationData` is Documents, not Library (`App.AppFolder` has
why it is not used there).

Release builds treat every warning as an error, as in the desktop CRT.

**After editing `src/CRT.Mobile.iOS/Info.plist`, delete `src/CRT.Mobile.iOS/obj/<config>/net10.0-ios/<rid>/
AppManifest.plist`**: the iOS SDK rebuilds the compiled manifest only when its build settings change, never when
the file's content does, so the edit is silently left out (found 2026-12-11).

## Android

**The iPhone app is in charge, and this one identical to it**: "The iPhone leads, the Android app follows" above.

**Begun 2026-12-29** (owner request: "start on the Android version in the emulator"); in no store yet. Run in the
emulator, on Android 10, 15 and 16 and as a tablet on 16, and since 2026-12-30 on the owner's Galaxy A17 5G (SM-A176B),
on Android 16 (One UI 8.5) and, updated the same day, on Android 17 (One UI 9). `src/CRT.Mobile.Android/` starts the shared project
and answers what the iPhone app answers, each set in `MainApplication`: `PlatformHttp.DotNet` (below), `AndroidOpener` (files through AndroidX's
FileProvider in the phone's own apps, under the title tapped - Avalonia 12.2.1's launcher hands over a bare path no app
can read), `AndroidNetwork`, `AndroidAutoLock`, `AndroidDevice`, `AndroidLaunchScreen` (Android 12 and later keep the
app's own light or dark mode, and draw the start screen in it; for 10 and 11 the app keeps it, in `shared_prefs/start_screen.xml`), `AndroidTheme` and `AndroidWindow` (below), a tap's
click and vibration (`AndroidTapFeedback`, below), and
`PlatformFolders.Cache`, as .NET names no cache folder on Android. What the About page calls the app and the device is `Logic/DeviceWords`.

- **The id is `dk.classic_repair_toolbox.crt`** (Android takes no "-"), permanent once in Google Play. `MainActivity`'s
  Name never changes either: home-screen shortcuts know the app by it.
- **Its requests go through .NET's own handler, never Android's** (`PlatformHttp.DotNet`, 2026-12-29), which an
  `HttpClient` gets there by itself: a request cancelled or cut off after it was sent came out of Android's as a
  `WebException`, which nothing here catches - so the feedback page left while sending would have ended the app - and a
  download that stopped coming was never given up. Both seen in a small app on Android 16, as was .NET's: the errors the
  shared code knows, as fast, and a bad certificate refused. **It asks Android for no proxy**, so `AndroidProxy` hands
  it the phone's own (tried 2026-12-29: `adb shell settings put global http_proxy <host>:<port>`, `:0` is none again).
- **A VPN alone is not mobile data** (`MobileData.OnAndroid`): Android calls every VPN metered unless its app says
  otherwise, and on Wi-Fi with one "Download over Wi-Fi only" stopped every update. A VPN over mobile data still is.
- **A file that is ready while the app is off the screen opens as it comes back** (`AndroidOpener.CameToScreen`):
  Android lets no app open another from there, and says nothing. Android 16 also takes the network from an app a few
  seconds after it was left, so a download under way then fails, and is tried again at the next tap.
- **About's changelog begins after the version that was the newest before Android's first**
  (`DeviceWords.LastVersionElsewhere`, 1.1.0), as those were the iPhone's; with none to show, its heading is hidden.
- **Back on the first page puts the app aside, as the home button does** (`MainActivity.PutAside`, 2026-12-30): left to
  Android it threw the app's screen away, seen on Android 10 and 16 and on the A17.
- **Android may still throw the app's screen away while the app runs on** (tried with `adb shell settings put global
  always_finish_activities 1`, 0 is off again). So the app is put on each new screen by `App.ScreensOf`, in a new `PageNavigationHost` - Avalonia's, used
  again, came back empty - and the hardware list asked for again, as Avalonia raises no Activated for a new screen. A
  question open goes with the screen, and is answered Cancel (`MainView.OnDetachedFromVisualTree`). `AppTests` holds
  all three. In the emulator: bold text, `adb shell settings put secure font_weight_adjustment 300` (0 is off again).
- **"System" is the phone's own mode as `AndroidTheme` reads it** (`Views/PhoneTheme`, told by
  `MainActivity.OnConfigurationChanged`), not Avalonia's answer, which stays the app's own Light or Dark after System is
  chosen (2026-12-29). Read from the application, never the activity, whose answer AppCompat keeps as it was at the start.
- **The app's text keeps its own sizes**, whatever text size the phone is set to, as on the iPhone: Avalonia 12.2.1 does
  not read it.
- **A tap's click and vibration are given by the app itself, Avalonia told to give none** (`AndroidTapFeedback`, set as
  `TapFeedback.ByHand`; owner report, 2026-12-31: the two switches did nothing on the A17). Avalonia 12.2.1 asks for the
  click that is silent while the phone's own touch sounds are off, as a new Samsung's are (`adb shell settings get system
  sound_effects_enabled`), and for a vibration the A17 turns down ("ignored_unsupported" in `adb shell dumpsys
  vibrator_manager`). The app asks for the click with a volume, heard whatever that setting says and never on silent, and
  for Android's "click" vibration (the VIBRATE permission) where the phone's motor makes it (`TapFeedback.MakesClick`: as
  the phone says; one that does not know, and Android 10, by whether its motor has strengths - tried on no such phone
  yet), else for a plain one of 70 ms, which the A17's motor takes to come up to speed: at 20 ms the phone's motion
  sensor saw nothing, at 45 (the phone's own at the strength it comes with) little, and the owner felt neither.
  **"Finished" in Android's vibration log is no proof that the phone moved** - the accelerometer, read while it is
  played, or a hand, is.
- **The back button and back gesture reach `MainView.OnSystemBackButtonPressed`**: a question open is cancelled first.
- Release builds send usage statistics to the live server, as on the iPhone: try things in a Debug build.
- **The phone's own bars are painted by hand, again each time the theme turns** (`AndroidWindow`, told by
  `Views/WindowGround`): Android reads the window's colors once, as it makes the screen, so a phone turned from light to
  dark with the app open kept white bars with white signs - on Android 10, and on 15 with three buttons, which is what
  Samsung's phones come with. Avalonia's `TopLevel.SystemBarColor` does nothing here, as `PageNavigationHost` draws the
  app behind the bars. **Behind three buttons lies a veil of the theme's ground**, or they are not seen over a schematic
  turned sideways: Android 15 and later draw it themselves, but Avalonia turns it off on 16 each time its surface comes
  to the screen, so `AndroidWindow.VeilKept` turns it on again before the window is drawn; with swipes there is none.
  Three buttons in the emulator: `adb shell cmd overlay enable com.android.internal.systemui.navbar.threebutton`
  (`...navbar.gestural` for swipes); dark and light: `adb shell cmd uimode night yes|no` (Android 10 after `adb root`);
  sideways, once the app is open: `adb shell cmd window user-rotation lock 1` (Android 10: `settings put system
  accelerometer_rotation 0`, then `user_rotation 1`), and `... user-rotation free` afterwards: left locked,
  the owner's phone does not turn in the hand (2026-12-31).
- **256 MB of graphics memory for Avalonia** (`MainApplication.GraphicsBytes`): with its own 28 MB the largest schematic
  (6000 x 4611, 106 MB) was sent to the graphics chip anew for every frame - dragged about, 10 frames a second on the
  Mac's emulator, 61 with it (2026-12-29). Measured by `adb shell dumpsys SurfaceFlinger --timestats` round an `input
  swipe`. **The iPhone app still has the 28 MB.** Open, the app held about 300 MB with that schematic, and let go of it;
  on the A17 it held 530 - 770 MB, 240 - 470 after leaving it, not growing over 19 times, and dragged as smoothly.
- **Nothing is backed up** (owner decision, 2026-12-29): `allowBackup` false and `Resources/xml/no_backup.xml`, so the
  settings and the feedback address stay on the phone as About says. `adb shell bmgr backupnow
  dk.classic_repair_toolbox.crt` answers "Backup is not allowed".
- **The home-screen icon is the iPhone's and Google Play's** (owner request, 2026-12-29: "make the icons match" - on white
  until then): the monitor on `drawable/icon_ground.xml`, a dark blue glow measured off `CRT-AppStore.png`, so new art
  there means new colors here. A single-color picture too (`drawable/icon_monochrome.xml`, the same monitor drawn as
  shapes), for the home screens that give every icon the wallpaper's color.
- **The start screen is the iPhone's, measure for measure** (`Resources/layout/start_screen.xml`; owner request,
  2026-12-30): the icon, the name and the version, fading into the first page in 250 ms as iOS does. `AndroidStartTests`
  works out every place, size, font and color from the iPhone's `LaunchScreen.xib`, so a change there is made here too.
  Android draws no such screen itself, so `AndroidStartScreen` does, **on a thread of its own, in two windows over and
  under the app's**, while the app is made on the main one (`MainApplication.MakeReady`, called by `MainActivity` once the
  start screen is on its way) - its header says what each part is for, all of it filmed on the A17. From the tap until
  then, some 0.4 s, the phone shows the ground alone: from Android 12 it takes one centred picture there and no text.
- **How long a start takes is "Fully drawn" in Android's log**, not "Displayed", which is the start screen:
  `adb logcat -d | grep "Fully drawn"`. On the A17 2.0 - 2.3 s, with the start screen up after 0.4 - 0.6. To see one,
  `adb shell screenrecord` it: a screenshot misses what lasts a moment.
- **The whole app is compiled ahead of time** (`AndroidEnableProfiledAot` false, owner decision, 2026-12-30): .NET's own
  choice of a part of it started 0.9 s slower on the A17, and the app file is 7 MB smaller with it.
- **What the app remembers is in `files/CRT-Mobile/`** in its own folder (`settings.json`, `board-views.json`), and a
  Debug build's can be read and written: `adb shell run-as dk.classic_repair_toolbox.crt cat files/CRT-Mobile/settings.json`.
- **To try a Release build in the emulator without sending statistics**: airplane mode on, or `{"sendUsage":false}` in
  that file (after `adb root`; owned by the app) before its first start. It started in 0.6-0.9 s on 2026-12-29.
- **Google Play is prepared, nothing is done there yet** (2026-12-29): `store/google-play/` has `listing.md` (every field
  and declaration, ready to paste), `release.md` (account, upload key, upload file, closed test, each later version),
  `first-day.md` (the checklist for the first real phone), `testers.md` and `pictures/`. A change either store must hear
  about goes into `store/next-version.md`, the one list for both. The upload key lies in `~/Library/Android/keys`, never
  in this public repository.
- **`CHANGELOG.md` never names Android**: the iPhone app shows it too, and Apple refuses the name of another phone system
  in an app or its texts (App Review guideline 2.3.10).
- **Google Play's screenshots are taken by `tools/store-screenshots/android.sh phone|tablet|foldable`**, from a Debug
  build, in emulators of the exact size that it makes and deletes; the feature graphic and icon by
  `swift tools/store-screenshots/feature-graphic.swift` (its header has the command). Retaken when a page they show changes, as the App Store's.
- **The app keeps its page while the screen changes shape**, as a phone unfolds (seen with `adb shell wm size 2000x2000`
  on a component, 2026-12-29) - Google asks for it of every app from April 2027, with three foldable screenshots.
- **In the hand it feels as the iPhone does** (the owner, both side by side on the A17's Android 17, 2026-12-31): pinch,
  drag, flick, double-tap, the swipe back - and, once mended the same day, the click is heard and the vibration felt.
  Android 16's emulator writes each vibration down: `adb
  shell dumpsys vibrator_manager`. Not tried: Android 11 to 14. **Android 17 is tried on the A17 alone** - its
  systems (37.0 and 37.2, and 37.0 with 16 KB pages) never start in emulator 37.3.10 on the owner's Mac (macOS 27.3): the emulator hangs with "mprotect
  failed: Permission denied" in its log (2026-12-29).

**On a new Mac**, once (`dotnet workload install android --version <the iOS workload's set>` keeps the iPhone tools'
version; the second line accepts Google's Android SDK licence, which the owner agreed to on 2026-12-29):

```sh
dotnet workload install android --version 10.0.405.2
dotnet build src/CRT.Mobile.Android/CRT.Mobile.Android.csproj -t:InstallAndroidDependencies \
    -p:AndroidSdkDirectory=$HOME/Library/Android/sdk -p:JavaSdkDirectory=$HOME/Library/Android/jdk -p:AcceptAndroidSDKLicenses=True
export JAVA_HOME=$HOME/Library/Android/jdk ANDROID_HOME=$HOME/Library/Android/sdk
$ANDROID_HOME/cmdline-tools/*/bin/sdkmanager emulator "system-images;android-36;google_apis;arm64-v8a"
$ANDROID_HOME/cmdline-tools/*/bin/avdmanager create avd -n CRT_Android_16 -d pixel_7 -k "system-images;android-36;google_apis;arm64-v8a"
```

Beside it on the owner's Mac: `CRT_Android_10`; `CRT_Tablet_Android_16` (`-d pixel_tablet` - made from a phone's
profile, a tablet gets that phone's camera cutout, an empty band over every page); and `CRT_A17_Android_15`, the size
of the owner's Galaxy A17 (`-d medium_phone`, then in its `config.ini` `hw.lcd.width=1080`, `hw.lcd.height=2340`,
`hw.lcd.density=450`, `hw.ramSize=4096`).

The app in the emulator (`adb` is in `~/Library/Android/sdk/platform-tools`). Naming the processor makes the build much
faster - without it, the app is built for every kind there is:

```sh
~/Library/Android/sdk/emulator/emulator -avd CRT_Android_16 &       # the phone's screen in a window; -no-window without
dotnet build src/CRT.Mobile.Android/CRT.Mobile.Android.csproj -p:RuntimeIdentifier=android-arm64
adb install -r src/CRT.Mobile.Android/bin/Debug/net10.0-android/android-arm64/dk.classic_repair_toolbox.crt-Signed.apk
adb shell am start -S -n dk.classic_repair_toolbox.crt/.MainActivity
adb shell "am start -S -n dk.classic_repair_toolbox.crt/.MainActivity --es CRT_START 'Commodore/C64/250407|Board layout|U7'"
adb exec-out screencap -p > shot.png
```

`adb shell input tap` works on Android 16, but on Android 10 the app never hears it (nothing says it is a finger) - a
finger there is `sendevent` on the touch screen named `virtio_input_multi_touch_1`, after `adb root`.

## On the developer's own phones

**Every change goes onto both phones**, so they never show two different apps: the iPhone when it is on a cable, as below, and
the Galaxy A17 on a cable or over Wi-Fi with the Release build "CRT Dev", installed and started:

```sh
adb connect <the phone's address>:5555           # over Wi-Fi; nothing to do on a cable
dotnet build src/CRT.Mobile.Android/CRT.Mobile.Android.csproj -c Release -p:RuntimeIdentifier=android-arm64 \
  -p:ApplicationId=dk.classic_repair_toolbox.crt.dev
adb install -r src/CRT.Mobile.Android/bin/Release/net10.0-android/android-arm64/dk.classic_repair_toolbox.crt.dev-Signed.apk
adb shell am start -S -n dk.classic_repair_toolbox.crt.dev/dk.classic_repair_toolbox.crt.MainActivity
```

The reply says which phone has it, and which was not connected.

**The A17 over Wi-Fi** (owner request, 2026-12-30; as fast as the cable): switched on over the cable with `adb tcpip 5555`,
and again each time the phone has restarted. Its address is asked for over the cable (`adb shell ip -4 addr show wlan0`) - it
is on another network than the Mac, so `adb` never finds it by itself. With the cable in too the phone is listed twice,
and every `adb` command needs `-s <name>`, or `ANDROID_SERIAL` set.

### The iPhone

**Every change goes onto the iPhone when it is on a cable** (owner request, 2026-12-12: "every time you have made any
change, and my iPhone is connected with a cable, then you must update the phone with the new update"). Once a change
to anything built into the app (`src/`, `CHANGELOG.md`, the licence texts) is done - builds, tests green - and before
handing over: `xcrun devicectl list devices` for the iPhone (`Reality` physical, `State` connected), then `xcrun
devicectl device info details --device <id>` for `Transport Type: wired`. Wired: the Release build below, installed
and launched; a profile run out is renewed first (the `xcodebuild` line). Over Wi-Fi or not connected: skipped, and the
reply says so. A change only to tests or notes such as this file needs no install. The reply says it is on the phone.

Signed by the paid team (`9Y4F7KJ2D2`, read off the app's own profile 2026-12-31; the first ones were the owner's free
"Personal Team"'s), **under the bundle id `dk.classic-repair-toolbox.crt.dev`**, never the real one, so it lies beside
the App Store's app instead of taking its place.
The real id is the iOS project's `ApplicationId` (not in Info.plist, where it would win), so the command line
can give the dev one - and with it the home-screen name "CRT Dev", which tells it from the App Store's and
TestFlight's "CRT".

Only Xcode can make the certificate and the provisioning profile, so `tools/xcode-signing/` is a tiny Xcode project
for the dev id, with the owner's team chosen in it (2026-12-11). **The profile now lasts until 2027-12-17** (read
2026-12-30; signed with the free team by mistake, it lasts 7 days); after that the app
stops launching, and the profile is renewed, and the app rebuilt (it carries the profile inside), with:

```sh
xcrun devicectl list devices                     # the iPhone's id
xcodebuild -project tools/xcode-signing/CRTSigning.xcodeproj -scheme CRTSigning -destination 'id=<iphone>' -allowProvisioningUpdates build
dotnet build src/CRT.Mobile.iOS/CRT.Mobile.iOS.csproj -c Release -r ios-arm64 -p:ApplicationId=dk.classic-repair-toolbox.crt.dev
xcrun devicectl device install app --device <iphone> src/CRT.Mobile.iOS/bin/Release/net10.0-ios/ios-arm64/CRT.Mobile.iOS.app
xcrun devicectl device process launch --device <iphone> dk.classic-repair-toolbox.crt.dev
```

Release, not Debug, so pinching and dragging run at the speed people will get. The first signing asks for the
**Mac's login password** (the "login" keychain's) - answered with "Always Allow", it does not ask again. A first
install on a phone is refused until the developer is trusted there: Settings > General > VPN & Device Management.
