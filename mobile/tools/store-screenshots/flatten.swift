// ###########################################################################################
// THE APP STORE SCREENSHOTS WITHOUT AN ALPHA CHANNEL: the simulator saves RGBA PNGs, and Apple's
// screenshot rules have asked for images without transparency (code review, 2026-12-13). Each
// PNG is rewritten as RGB, its pixels drawn on white - a simulator's screenshot is opaque, so
// none changes. Run after taking them:
//
//   swift tools/store-screenshots/flatten.swift store/screenshots/*.png
// ###########################################################################################
import CoreGraphics
import Foundation
import ImageIO
import UniformTypeIdentifiers

for path in CommandLine.arguments.dropFirst() {
    let url = URL(fileURLWithPath: path) as CFURL
    guard let source = CGImageSourceCreateWithURL(url, nil), let image = CGImageSourceCreateImageAtIndex(source, 0, nil) else {
        print("cannot read \(path)"); exit(1)
    }
    let space = CGColorSpace(name: CGColorSpace.sRGB)!
    guard let context = CGContext(data: nil, width: image.width, height: image.height, bitsPerComponent: 8, bytesPerRow: 0,
                                  space: space, bitmapInfo: CGImageAlphaInfo.noneSkipLast.rawValue) else {
        print("cannot draw \(path)"); exit(1)
    }
    let rect = CGRect(x: 0, y: 0, width: image.width, height: image.height)
    context.setFillColor(CGColor(red: 1, green: 1, blue: 1, alpha: 1))
    context.fill(rect)
    context.draw(image, in: rect)
    guard let flat = context.makeImage(),
          let destination = CGImageDestinationCreateWithURL(url, UTType.png.identifier as CFString, 1, nil) else {
        print("cannot write \(path)"); exit(1)
    }
    CGImageDestinationAddImage(destination, flat, nil)
    guard CGImageDestinationFinalize(destination) else {
        print("cannot write \(path) - it is left as it was"); exit(1)
    }
    print("flattened \(path) \(image.width)x\(image.height)")
}
