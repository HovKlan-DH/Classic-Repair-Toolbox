CRT icon - Mac files
====================

CRT-icon-mac.icns
  The Mac app icon in Apple's standard layout: a 824 x 824 rounded square
  centred on a 1024 x 1024 canvas, with transparent margins and a soft shadow.
  Use this for a .NET / Avalonia (or any non-Xcode) app: put it in
  MyApp.app/Contents/Resources/ and name it in Info.plist (CFBundleIconFile).

CRT-icon-mac-1024.png and appiconset-png/
  The same icon as PNGs, 16 to 1024 px. For an Xcode Mac app that uses an
  asset catalog: Assets.xcassets > AppIcon > macOS, and fill each slot with
  the PNG of matching pixel size (e.g. "32pt 2x" = 64 px).

alternative-fullsquare/
  The classic art filling the whole square, fully opaque, as .icns and PNG.
  Only to test if macOS 26 puts the standard icon in a gray box on your Mac:
  macOS 26 rounds a fully opaque square itself, but older macOS versions show
  it with square corners.

icon-composer/1-monitor.png
  Foreground layer for Apple's Icon Composer (Liquid Glass icons, macOS 26 /
  iOS 26 and later). Transparent, already positioned on the 1024 canvas.
  In Icon Composer: drag it in as a layer, then set the background fill to a
  gradient from #34405F (top/centre) to #151925 (edges). One .icon file then
  covers both the iPhone and Mac versions of an Xcode app.
