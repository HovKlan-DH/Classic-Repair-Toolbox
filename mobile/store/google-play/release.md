# Releasing on Google Play

The steps from a new developer account to the app on Google Play, and **what to do for each later version**. The texts
and answers to type in are in `listing.md`; this file says where they go and how the app gets there. `first-day.md` is
the checklist for the first real phone, and `testers.md` keeps the closed test's notes. Every path and command is from
the `mobile/` folder.

**Nothing has been done on Google Play yet** (2026-12-29): no account, no key, no upload. What Google asks was read from
its help pages that day; what Play Console looks like was not seen, so a page may be named otherwise.

## Before you begin: three decisions

1. **The account: personal or organization.** It decides how long the way to Google Play is.

   | | Personal | Organization (BytesForever) |
   |---|---|---|
   | Before the first release | A closed test: **12 people, opted in for 14 days in a row**, then an application Google usually answers within 7 days | A D-U-N-S number for the company; Google's testing rule speaks of personal accounts only |
   | Needs a real phone | Yes: Android 10 or later, checked with Google's Play Console app | Not said |
   | Shown on Google Play | Your legal name, country and email address - and your full address if you earn money there | The organization's name, address, email and phone |
   | Price | 25 US dollars, once | The same |

2. **The version.** `Directory.Build.props` says 1.1.0, which is the iPhone's released version and never changed. So the
   Android app starts with the **next version**, for both apps (`../next-version.md`) - which also mends About's "Source
   code on GitHub", a dead link in 1.1.0. **Its `CHANGELOG.md` entry never names Android**: the iPhone app shows the same
   changelog on About, and Apple refuses the name of another phone system in an app or its texts (App Review guideline
   2.3.10). That Android is new is said in Google Play's release notes, on GitHub and on the website instead.
3. **When.** From **April 2027** Google takes no new app or update without three foldable screenshots (made:
   `pictures/foldable/`) and a layout that fills every screen and survives turning and folding - which the app does. By
   August 2027 an update must be built for Android 17 (API 37); the app is built for Android 16 (API 36).

## Once: before the first upload

1. **Make the account** at <https://play.google.com/console/signup>. Have a passport or driving licence and a payment
   card in the same name ready. A personal account then asks for a check of a real phone: install **Google Play
   Console** from Google Play on it, sign in, and follow what it says - less than a minute.
2. **Make the upload key**, which proves that an upload comes from you. It lies outside the repository, which is public.
   The first line asks you to make up a password, the second keeps that password in the Mac's keychain (type it again):

   ```sh
   mkdir -p ~/Library/Android/keys && ~/Library/Android/jdk/bin/keytool -genkeypair -storetype PKCS12 \
     -keystore ~/Library/Android/keys/crt-upload.keystore -alias crt-upload \
     -keyalg RSA -keysize 4096 -validity 10950 -dname "CN=Classic Repair Toolbox"
   security add-generic-password -a crt-upload -s "CRT Google Play upload key" -w
   ```

   **Keep a copy** of the file and the password somewhere else (a password manager). Losing them does no lasting harm:
   Google holds the key the app itself is signed with, and an upload key can be replaced ("Good to know").
3. **Create the app**: Play Console > **Create app**, from `listing.md`'s first table. The package name is permanent.
4. **The privacy policy names the Android app** - done 2026-12-29. Google wants the app or its maker named there:
   <https://classic-repair-toolbox.dk/privacy/> speaks of iPhone, iPad and Android since that day.
5. **Fill in the app content and the listing** from `listing.md`: the Dashboard's **Set up your app** lists the tasks and
   checks them off. The app content page is under **Monitor and improve > Policy and programs**.

## Each upload

6. **Raise the build number.** `ApplicationVersion` in `src/CRT.Mobile.Android/CRT.Mobile.Android.csproj` (**`1`, never
   uploaded**). Every upload needs a higher one than any before it, on any track. It has nothing to do with the
   iPhone's.
7. **Build the upload file** - an app bundle (`.aab`), from nothing:

   ```sh
   export CRT_UPLOAD_PASSWORD="$(security find-generic-password -s 'CRT Google Play upload key' -w)"
   rm -rf src/CRT.Mobile.Android/bin/Release src/CRT.Mobile.Android/obj/Release
   dotnet publish src/CRT.Mobile.Android/CRT.Mobile.Android.csproj -c Release -p:AndroidPackageFormats=aab \
     -p:AndroidKeyStore=true -p:AndroidSigningKeyAlias=crt-upload \
     -p:AndroidSigningKeyStore=$HOME/Library/Android/keys/crt-upload.keystore \
     -p:AndroidSigningStorePass=env:CRT_UPLOAD_PASSWORD -p:AndroidSigningKeyPass=env:CRT_UPLOAD_PASSWORD
   ```

   The file is `src/CRT.Mobile.Android/bin/Release/net10.0-android/publish/dk.classic_repair_toolbox.crt-Signed.aab`
   (about 47 MB; a phone downloads some 24 MB of it). The one without `-Signed` beside it is not the one. Check it:

   ```sh
   F=src/CRT.Mobile.Android/bin/Release/net10.0-android/publish/dk.classic_repair_toolbox.crt-Signed.aab
   ~/Library/Android/jdk/bin/keytool -printcert -jarfile $F | grep Owner
   ~/Library/Android/jdk/bin/java -jar $(ls ~/.dotnet/packs/Microsoft.Android.Sdk.Darwin/36*/tools/bundletool.jar | tail -1) \
     dump manifest --bundle=$F | grep -oE '(package|versionCode|versionName)="[^"]+"|uses-permission android:name="[^"]+"'
   ```

   It must say `CN=Classic Repair Toolbox` (not "Android Debug"), the package without `.dev`, the new version and build
   number, and four permissions: INTERNET, ACCESS_NETWORK_STATE, VIBRATE and the app's own DYNAMIC_RECEIVER_... one. A new
   permission there is a new answer in `listing.md`.
8. **Upload it to the internal test**: Test and release > Testing > **Internal testing** > Create new release. At the
   very first one, **Play App Signing**: leave Google to make the app signing key (the choice already made). Then the
   release name and notes from `listing.md`, Next, and Start rollout. A warning about missing **debug symbols** is only
   that.
9. **Try it on your own phone.** On the internal test's **Testers** tab, make a list with your own Google address and
   open its link on the phone. It is the exact app Google Play will hand out. It sits beside "CRT Dev", and as a Release
   build it sends the usage statistics. Google also runs each upload on phones of its own (the pre-launch report); those
   may show up in the statistics as a few visits.

## The way out to everybody

10. **An organization account** goes from the internal test straight to step 14.
11. **A personal account: start the closed test.** Testing > **Closed testing** > Create track or Manage track. It needs
    the whole of step 5 done, and Google may review it first. Its **Testers** tab takes an email list or a Google Group,
    and gives the link each tester must open and accept. Ask for **15 to 20 people**, so 12 are still there at the end:
    somebody who leaves and comes back starts at day one. The Discord server and the desktop application's users are the
    ones to ask - and each needs a Google account and an Android 10 or later phone or tablet.
12. **While it runs, for 14 days in a row**: ask the testers to use the app and to send feedback in it, and write down
    in `testers.md` what they said and what was changed. Google asks for exactly that, and turns down a test nobody
    used.
13. **Apply for production access** on the Dashboard, once it says the test is long enough: the answers in `listing.md`
    and `testers.md`. Google usually answers within 7 days, by mail.
14. **Release it**: **Production** > Create new release > Add from library (the build already tested) > the countries
    (all) > Next > Save. Then **Publishing overview** > Send for review. A first review may take 7 days or more. The
    first release goes to everybody at once: a share of the phones first is only for updates. To choose the moment
    yourself, turn **Managed publishing** on first, in Publishing overview.

    **If Google turns it down**, the reason comes by mail and under Policy status. Fix the page or the app; a changed
    app needs a higher build number (step 6).

## Each later version

`../next-version.md` lists what changed, for both stores.

1. The version and `CHANGELOG.md`, as in `../release.md`, "Each later version", steps 1 - 2. One version for both apps,
   and one changelog, which never names Android (above, the second decision). A change only one of them has says which
   without the name: "on phones with three buttons at the bottom".
2. The build number (step 6).
3. The pictures, where a page they show has changed.
4. .NET for Android: a new one changes `src/CRT.Mobile/Licences/DotNetAndroid.txt`'s first line and its row in
   `THIRD-PARTY-NOTICES.md`.
5. Steps 7 - 9: build, internal test, your own phone.
6. **Production** > Create new release > Add from library. The release notes are the changelog's entry in plain words, at
   most **500 characters**. Start with a share of the phones (20% is a fair start), then raise it - it can be stopped.
7. The pages below, only when `../next-version.md` names a change to them, and whatever Play Console marks as missing:
   Google adds declarations now and then.

| App Store Connect | Play Console |
|---|---|
| What's New in This Version | The release's notes (500 characters) |
| Description, Promotional Text, Subtitle | Main store listing: full and short description |
| Keywords | None - Google reads the description |
| Screenshots | Main store listing: phone, tablet, foldable |
| App Privacy | App content > Data safety |
| Age rating | App content > Content rating |
| App Review notes | None - only sign-in details, and the app has no sign-in |
| Categories | Store settings |
| Digital Services Act: trader or not | Asked with the account; earning money there shows your full address |

## Good to know

- **A lost upload key**: make a new one (step 2, another file name), write out its certificate, and hand it in under
  Test and release > App integrity > Play app signing > **Request upload key reset**:

  ```sh
  ~/Library/Android/jdk/bin/keytool -export -rfc -alias crt-upload -keystore ~/Library/Android/keys/<the new file> \
    -file upload_certificate.pem
  ```

- **The internal test and "CRT Dev" can live on one phone**: they have different ids. The internal test's app and one
  installed from this Mac under the real id cannot - they are signed by different keys, and Android refuses the second.
- **An app moves between accounts**, should it start in the wrong one: Google has a transfer for it.
- The build is for 64-bit phones and tablets with Android 10 or later. Google Play hides it from the others.
