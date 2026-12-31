# Third-party notices

Classic Repair Toolbox for iPhone and iPad, and for Android, is licensed under the GNU General Public License v3 - see
[LICENSE](LICENSE), and the "Additional permission under GNU GPL version 3 section 7" at the end of
it, which lets the app, and code contributed to it, be passed on through an app store such as
Apple's App Store.

This file lists what the app ships with, and under what terms. The full texts - each copied from
the component's own licence and notice files - are in [src/CRT.Mobile/Licences](src/CRT.Mobile/Licences),
and the app shows them on its About page, under Licences. The hardware data the app shows is
downloaded from classic-repair-toolbox.dk when it is opened; none of it ships with the app.

---

## What the app ships with

| Component | License | Its text |
| --- | --- | --- |
| [Avalonia](https://github.com/AvaloniaUI/Avalonia) 12.2.1 (`Avalonia`, `Avalonia.iOS`, `Avalonia.Android`, `Avalonia.Themes.Fluent2`, `Avalonia.Fonts.Inter`) | MIT | [Avalonia.txt](src/CRT.Mobile/Licences/Avalonia.txt) |
| [Inter](https://github.com/rsms/inter) 3.019, the font the app is drawn in, inside `Avalonia.Fonts.Inter` - and two of its files in the Android app, for its start screen | SIL Open Font License 1.1 | [Inter.txt](src/CRT.Mobile/Licences/Inter.txt) |
| [CommunityToolkit.Mvvm](https://github.com/CommunityToolkit/dotnet) 8.4.2 | MIT | [CommunityToolkit.Mvvm.txt](src/CRT.Mobile/Licences/CommunityToolkit.Mvvm.txt) |
| [SkiaSharp](https://github.com/mono/SkiaSharp) 3.119.4 and HarfBuzzSharp 8.3.1.3, which Avalonia draws with, and the native Skia and HarfBuzz libraries inside them | MIT; the native libraries' parts each under their own license (BSD, Apache 2.0, FreeType, libpng, zlib, ICU and others - all in the text) | [SkiaSharp.txt](src/CRT.Mobile/Licences/SkiaSharp.txt) |
| [.NET](https://github.com/dotnet/runtime) 10.0.16, the runtime the app runs on | MIT; its parts each under their own license (all in the text) | [DotNet.txt](src/CRT.Mobile/Licences/DotNet.txt) |
| [.NET for iOS](https://github.com/dotnet/macios) 27.3 (`Microsoft.iOS`), in the iPhone and iPad app | MIT | [DotNetIos.txt](src/CRT.Mobile/Licences/DotNetIos.txt) |
| [.NET for Android](https://github.com/dotnet/android) 36.1 (`Microsoft.Android`), in the Android app | MIT; its parts each under their own license (all in the text) | [DotNetAndroid.txt](src/CRT.Mobile/Licences/DotNetAndroid.txt) |
| [AndroidX, Kotlin](https://github.com/dotnet/android-libraries) and what comes with them (`Xamarin.AndroidX.*`, `Xamarin.Kotlin.*` and others, all named in the text), which `Avalonia.Android` brings into the Android app | Apache 2.0; Microsoft's packages of them MIT | [AndroidX.txt](src/CRT.Mobile/Licences/AndroidX.txt) |

Each asks for its copyright and license notices to go with every copy of the app, which the About
page's Licences do.

## What does not ship

| Package | License | Used for |
| --- | --- | --- |
| `Avalonia.Desktop` | MIT | The desktop preview (`CRT.Mobile.Desktop`), never shipped |
| `AvaloniaUI.DiagnosticsSupport` | MIT | The developer tools, in Debug builds only |
| `Avalonia.Headless`, `Microsoft.NET.Test.Sdk` | MIT | The tests |
| `xunit.v3.mtp-off`, `xunit.runner.visualstudio` | Apache 2.0 | The tests |

## When a package changes

A package added to Directory.Packages.props, or one upgraded - and SkiaSharp, HarfBuzzSharp and
.NET, which come with Avalonia and the SDK - changes with it: its text in
[src/CRT.Mobile/Licences](src/CRT.Mobile/Licences), taken from the package's own files (each text's
header names the version it was taken from), its row in `Licences.On`
([src/CRT.Mobile/Logic/Licences.cs](src/CRT.Mobile/Logic/Licences.cs)), and this file.
`LicencesTests` fails for a package in Directory.Packages.props that is neither shown nor listed
as not shipping.
