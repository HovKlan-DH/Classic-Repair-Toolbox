# Releasing on the App Store

The steps from Apple's approval mail to the app on the App Store, and **what to do for each later version**. The
texts and answers to type in are in `listing.md`; this file says where they go and how the app gets there.
`next-version.md` lists what has changed since the version on the App Store, and where each change goes. Every path
and command is from the `mobile/` folder.

Everything here uses the **paid team** (Team ID `9Y4F7KJ2D2`) - in Xcode and on the web it is the one *without*
"(Personal Team)" after the name. The free Personal Team keeps signing only the `.dev` app on your own iPhone (see
CLAUDE.md).

**Version 1.0.0, build 1, was submitted on 2026-12-15; version 1.1.0, build 2, on 2026-12-18, and in the App Store
since 2026-12-22.**

## Where things are in App Store Connect

<https://appstoreconnect.apple.com> > **Apps** > Classic Repair Toolbox. Three tabs at the top: **Distribution**
(everything below), **Analytics** and **TestFlight**. The left column of Distribution, as it was on 2026-12-15:

| Left column | Page | What it holds |
|---|---|---|
| iOS App | the version, e.g. "1.0.0 Prepare for Submission" | Per version: screenshots, texts, build, review notes, release |
| General | **App Information** | For every version: name, subtitle, categories, content rights, age rating |
| General | **App Compliance** | This app's Digital Services Act status, China mainland's declarations and ICP number, other countries' permits |
| General | **App Review** | Apple's messages about a review - a rejection's reasons |
| Trust & Safety | **App Privacy** | The privacy policy's address and the data the app collects - **Publish** after every change |
| Trust & Safety | App Accessibility | Optional accessibility labels - not filled in |
| Monetization | **Pricing and Availability** | Price and countries; **iPhone and iPad Apps on Apple Silicon Macs** and **on Apple Vision Pro**, both unticked (owner decision, 2026-12-17: the desktop CRT, not this app, is to go to the Mac App Store) - leave them so |

Outside the app, on App Store Connect's start page: **Business** - the agreements (the Free Apps Agreement runs
2026-12-12 to 2027-12-13), the account's Digital Services Act answer (Agreements tab > Compliance), the legal entity
and the Paid Apps Agreement (only needed to sell).

**The version page**, top to bottom:

- **Product Page Information:**
  - **Header** and **Search Results**: iOS 27's optional wide pictures (3840 x 1646 or 5244 x 2950). Left empty.
  - **The screenshots box**, one tab per device. **iPhone with Dynamic Island (medium display)** is the required one
    and takes 1206 x 2622 (`screenshots/captioned/iphone/` from 1.1.0, `screenshots/medium/` for 1.0.0). **iPad 13"
    display** is required from 1.1.0, the first version with the iPad (2064 x 2752 or 2752 x 2064,
    `screenshots/captioned/ipad/`); Apple Watch stays empty;
    **iPhone Duo** is needed from April 2027 (see "Good to know").
  - **What's New in This Version**: only from the second version on.
  - Promotional Text, Description, Keywords, Support URL, Marketing URL, **Version**, Copyright.
- App Clip and iMessage App: none, left closed.
- **Build**: the uploaded build, chosen with Add Build.
- **App Review Information**: sign-in (not required), contact (name, phone with country code, email), notes,
  attachment (none).
- **App Store Version Release**: manually.

## Once: before the first upload (done 2026-12-15)

1. **Sign in at <https://developer.apple.com/account>** and accept the agreement it shows, if any. Note the paid
   team's **Team ID** (Membership details) - ten letters and digits.
2. **Register the bundle id.** Certificates, Identifiers & Profiles > Identifiers > the blue **+** next to
   "Identifiers" > App IDs > App:
   - Description: `Classic Repair Toolbox`
   - Bundle ID: **Explicit**, `dk.classic-repair-toolbox.crt`
   - Capabilities: none (leave every box as it is)

   Continue, Register. The id is permanent and can never be used by another app.
3. **Make the distribution certificate.** Xcode > Settings > Accounts > your Apple ID > the paid team > **Manage
   Certificates** > **+** > **Apple Distribution**. It goes into the Mac's login keychain, with its private key.
   (After an Xcode update, its first-start window must be finished first - Settings is greyed out until then.)
   Check that it is there:

   ```sh
   security find-identity -v -p codesigning
   ```

   It shows `"Apple Distribution: <your name> (<Team ID>)"` - that whole text in quotes is the signing key below.
4. **Make the App Store profile.** Back on the web: Profiles > **+** > Distribution > **App Store Connect** > App
   ID `dk.classic-repair-toolbox.crt` > the Apple Distribution certificate > Profile Name `CRT App Store` >
   Generate > **Download**. Double-clicking the file did not install it on 2026-12-15; copy it instead to
   `~/Library/Developer/Xcode/UserData/Provisioning Profiles/<its UUID>.mobileprovision` (Claude can do that).
5. **Make the app's record.** <https://appstoreconnect.apple.com> > Apps > **+** > New App:
   - Platforms: iOS
   - Name: `Classic Repair Toolbox`
   - Primary Language: English (U.S.)
   - Bundle ID: `dk.classic-repair-toolbox.crt` (in the list once step 2 is done)
   - SKU: `crt-iphone`
   - User Access: Full Access
6. **Answer the account's questions** (once for the whole account): Business > Agreements > Compliance > Digital
   Services Act > **Complete Compliance Requirements**. Until answered, the app is not offered in the EU. A free app
   needs no bank or tax details. **Changing the account to a trader changes every app in it**, and Apple keeps a
   trader's apps out of the EU until the trader's details are verified: found 2026-12-25, when this app was missing
   in all 27 EU countries, still "Ready for Distribution" and in the App Store everywhere else, after the account was
   changed for another, paid app. This app's own answer is under the app > **App Compliance** > Digital Services Act >
   Edit: not a trader, as `listing.md` says. Set so, the app was back in all 27 within two hours, with no new version.
   To check a country: `https://itunes.apple.com/lookup?id=6847533998&country=dk` (without a country it answers for
   the US alone).

## Each upload

7. **Raise the build number.** `ApplicationVersion` in `src/CRT.Mobile.iOS/CRT.Mobile.iOS.csproj` (**`2` was the
   last uploaded**, 1.1.0's, 2026-12-18). Every upload needs a higher one than any build uploaded before - a rejected or never-released
   one too - also when the version stays the same.
8. **Build the .ipa** with the real bundle id (the project's own, so no `ApplicationId` here), signed for the App
   Store - **from nothing**, so the first line takes the last Release build away (2026-12-18: built on top of earlier
   ones, the file was 25 MB, without the symbols that make Apple's crash reports readable):

   ```sh
   rm -rf src/CRT.Mobile.iOS/bin/Release src/CRT.Mobile.iOS/obj/Release
   dotnet publish src/CRT.Mobile.iOS/CRT.Mobile.iOS.csproj -c Release -r ios-arm64 \
     -p:CodesignKey="Apple Distribution: <your name> (<Team ID>)" \
     -p:CodesignProvision="CRT App Store"
   ```

   The file is `src/CRT.Mobile.iOS/bin/Release/net10.0-ios/ios-arm64/publish/CRT.Mobile.iOS.ipa` (about 33 MB - much less, and the symbols are missing).
   Check that it is the real app, not the `.dev` one:

   ```sh
   rm -rf /tmp/crt-ipa && unzip -q src/CRT.Mobile.iOS/bin/Release/net10.0-ios/ios-arm64/publish/CRT.Mobile.iOS.ipa -d /tmp/crt-ipa
   codesign -dv /tmp/crt-ipa/Payload/CRT.Mobile.iOS.app 2>&1 | grep -E "^Identifier|TeamIdentifier"
   ```

   It must say `Identifier=dk.classic-repair-toolbox.crt` and the paid team's Team ID.
9. **Upload it with Transporter** (Apple's free app, from the Mac App Store): sign in with your Apple ID, drag the
   .ipa in, **Deliver**. Transporter checks the file first and names anything Apple refuses. The row then says
   "Delivered"; App Store Connect processes the build (it took minutes on 2026-12-15) and the row says "The app is
   ready for internal testing". Apple's mail may come later, or not at all.
10. **Try it through TestFlight on your iPhone** before anyone else gets it. App Store Connect > the app >
    **TestFlight** tab > Internal Testing: the group made for the first build gets each new build (or add it under
    Builds). The **TestFlight** app on the iPhone installs it. It is the exact file the App Store will hand out -
    the real bundle id, so it sits beside the `.dev` app (an orange dot before its name) - and, as a phone's
    Release build, it sends the usage statistics too.

## The first version's page, and the review (done 2026-12-15)

11. **Fill in App Store Connect from `listing.md`** (copy from VS Code's preview, ⇧⌘V, so the `>` marks stay out):
    - **App Information**: subtitle, categories, content rights, age rating.
    - **Pricing and Availability**: Free, all countries and regions; "Make this app available" unticked for Apple silicon Macs and for Apple Vision Pro (done 2026-12-17).
    - **App Privacy**: Edit > the privacy policy URL; Get Started > "Yes, we collect data" > the four data types;
      each type's **Set Up** (purpose, linked, tracking) as `listing.md`'s table has them; **Publish** - that
      publishes only these answers, not the app.
    - **App Compliance**: Security Assessment and AI Generated or Synthetic Content (China mainland) - **No** to
      both. No ICP filing number, so the app is not offered in China mainland; everywhere else is unaffected.
    - **The version**: the version number the same as the build's (`1.0.0`, not "1.0" - the build is only offered
      when they match); the screenshots from `screenshots/medium/` in their numbered order; promotional text,
      description, keywords, support and marketing URLs, copyright; **Build** > Add Build > the uploaded build;
      **App Review Information**; **Version Release**: manually. **Save.**
12. **Submit**: Add for Review, then Submit to App Review. The status goes Waiting for Review, In Review (most
    reviews take a day or two), then **Pending Developer Release** - press **Release This Version**. Within a day the
    app shows in every country's App Store.

    **If Apple rejects it**, the reason comes under **App Review** in the left column (and by mail). Answer there
    when it is a misunderstanding. Texts and answers are fixed on their pages and submitted again; when the app
    itself must change, fix it, raise the build number (step 7), upload again, pick the new build on the version
    page, and submit again. Changing the version page while it waits for review can pull the submission back.

## Each later version

In this order. `next-version.md` is the list of what changed; this is where each kind of thing goes.

**In the repository, before building:**

1. Go through **`next-version.md`**.
2. The new version in `Directory.Build.props`, as `CHANGELOG.md`'s newest entry and on the launch screen
   (`src/CRT.Mobile.iOS/Resources/LaunchScreen.xib`'s "Version number" label) - the tests fail otherwise. **No label**
   ("1.1.0", not "1.1.0-alpha.1") in a build for the App Store: About and the launch screen show the version whole.
3. The build number raised (step 7).
4. **Screenshots** retaken where a page they show has changed (CLAUDE.md says how): the 6.9" pictures in
   `screenshots/`, then `screenshots/medium/` made from them; the iPad's in `screenshots/ipad/` (from 1.1.0). From
   April 2027 the iPhone Duo pictures too. Then the captioned sets made again from them (from 1.1.0; CLAUDE.md),
   also when only a caption or the order changed - the order is `screenshots/captions.txt`'s lines.
5. .NET for iOS made for the installed Xcode: `dotnet workload list`'s ios version (27.3.x) against `xcodebuild
   -version` (27.3). The App Store updates Xcode by itself, and the build then stops with "requires Xcode ..." until
   `dotnet workload update` brings the matching .NET for iOS - which came a few days after Xcode 27.3 (2026-12-15 to
   12-18); `<ValidateXcodeVersion>false</ValidateXcodeVersion>` in the iOS project bridged that gap, and was taken
   out on 2026-12-22. A new .NET for iOS changes the first line of `src/CRT.Mobile/Licences/DotNetIos.txt` and its
   row in `THIRD-PARTY-NOTICES.md`, and its licence text if that changed (the pack's own `LICENSE`, in
   `~/.dotnet/packs/Microsoft.iOS.Sdk.net10.0_<version>/<version>/`).
6. The certificate and profile still valid - both run to **2027-12-15**; after that, steps 3 - 4 again.

**Build, upload, try:** steps 8 - 10.

**App Store Connect:**

7. **Distribution** tab > the **+** next to "iOS App" in the left column > the new version number, exactly as
   `Directory.Build.props` has it (e.g. `1.0.1`).
8. **The new version's page** - most of it is carried over from the last version:

   | Field | What to do |
   |---|---|
   | **What's New in This Version** | Required for every update (up to 4000 characters): the changelog's entry, in plain words |
   | Screenshots (medium display) | Carried over; replace them with `screenshots/captioned/iphone/` when retaken or reordered, in the files' order |
   | iPad 13" screenshots | Required for a version with the iPad (from 1.1.0): `screenshots/captioned/ipad/`, in order; after that carried over |
   | iPhone Duo screenshots | Required from April 2027 for apps built with the iOS 27.1 SDK or later |
   | Promotional Text | Carried over; can also be changed at any time, without a review |
   | Description, Keywords | Carried over; change them as `next-version.md` says - they can only change with a version |
   | Support URL, Marketing URL | Carried over |
   | Copyright | The year, once a new one has begun (e.g. `2026-2027 Dennis Helligsø`) |
   | **Build** | Add Build > the new build |
   | App Review Information | Carried over; the notes changed when the way to a feature changed |
   | Version Release | Manually, with **Phased Release for Automatic Updates** on (owner decision, 2026-12-17): the update reaches those who update automatically over 7 days, and can be paused if a problem shows |

   **Save.**
9. **The other pages - only when `next-version.md` names them**, plus a look for anything marked "New" or
   "Missing Info":
   - **App Information**: subtitle, categories, the age rating's questions (Apple adds questions now and then and
     asks for them before the next submission).
   - **App Privacy**: the data types and their answers - and **Publish**.
   - **App Compliance**: new declarations appear here - and this app still a non-trader (step 6).
   - **Pricing and Availability**: price and countries.
   - **Business**: a red box means an agreement to accept or renew, or a compliance question.
10. **Submit**: Add for Review, then Submit to App Review (step 12). Apple names anything still missing.
11. Once the version is live: empty `next-version.md` (keep its header, now naming this version, its build and the day -
    the changelog hook reads there which version is released, so its date is never moved again).

## What changed, and where it goes

Which changes App Store Connect must hear about. Each one goes into `next-version.md` when it is made.

| A change to | Where it goes |
|---|---|
| Anything built into the app | A new version: the version number, `CHANGELOG.md`, What's New, a new build |
| A page that a screenshot shows | The screenshots, retaken, in the medium-display box |
| A feature (new, removed, renamed) | The description and promotional text; maybe the keywords; the review notes if it is one they name |
| The way to reach a page or feature | The review notes (App Review Information) |
| What is sent to a server, or a new server | **App Privacy** (answers + Publish), the privacy manifest `PrivacyInfo.xcprivacy`, About's Privacy text, the website's privacy policy |
| A new permission (camera, photos, location, ...) | Info.plist's reason text, App Privacy, the review notes |
| A package added or upgraded | The licences (CLAUDE.md); the privacy manifest if Apple mails ITMS-91053 about a "required reason" API |
| Encryption beyond HTTPS through iOS | Export compliance (`ITSAppUsesNonExemptEncryption` and App Store Connect's questions) |
| The minimum iOS, or iPad support | The description; for an iPad app, the iPad 13" screenshots |
| Computers added to the data | The description's "COMPUTERS SUPPORTED" and maybe the keywords - with the next version (the data needs no version) |
| Content that changes the age rating | App Information > age rating |
| Selling, ads or any income | Business: trader status (BytesForever) and the Paid Apps Agreement; App Privacy if ads come |
| A new year | Copyright |
| Apple's own new rules (screenshot sizes, SDK) | As Apple announces them - the iPhone Duo screenshots from April 2027 are the first |

## Good to know

- The distribution certificate and the App Store profile last **a year** (to 2027-12-15). When they run out, the
  app stays on the App Store - only a new upload needs new ones: make both again (steps 3 - 4).
- The certificate's private key exists only in this Mac's keychain. Losing it does no harm (a new certificate is
  made in step 3), but to build on another Mac, export it from Keychain Access (the certificate > Export, a `.p12`
  with a password).
- **iPhone Duo screenshots** (1398 x 2034 outer display, 2007 x 2853 inner): Apple's screenshot specifications say
  they are required from **April 2027** for any app built with the iOS 27.1 SDK or later. This app's builds use a
  newer SDK, so the first version sent after that needs them. Made for 1.1.0 (`screenshots/captioned/duo-outer/`;
  CLAUDE.md says how) - the outer display's set only: unfolded, the inner display is wide, so its schematic pages
  show the schematic alone and the component and pin pictures would not match their captions (owner decision,
  2026-12-17).
- Apple usually raises the SDK every upload must be built with each spring; an Xcode update can then come before
  .NET for iOS supports it (as Xcode 27.3 did, December 2026).
- The App Store's product page texts are English (U.S.) only.
