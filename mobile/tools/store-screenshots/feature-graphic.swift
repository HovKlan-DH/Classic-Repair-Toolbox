// ###########################################################################################
// GOOGLE PLAY'S FEATURE GRAPHIC (store/google-play/pictures/feature-graphic.png) and its app icon.
// The graphic is the wide picture at the top of the app's page: 1024 x 500, RGB without an alpha
// channel. Google wants no picture of a phone in it, no store's badge, no word on price or rank,
// not the app's icon again, and what matters near the middle, as its edges are cut off in places.
// So: what the app is for, in words, on the home-screen icon's dark blue, beside a piece of a
// board with a trace followed over it - taken from a store screenshot, with the app's own bars
// left out.
//
// The icon is the App Store's own picture (../Assets/CRT-icons/CRT-AppStore.png) at 512 x 512: a
// full square, as Google rounds its corners, and a 32-bit PNG, as Google asks, with nothing see-through.
//
//   swift tools/store-screenshots/feature-graphic.swift store/google-play/pictures/tablet/04-component.png \
//       330 170 800 724 ../Assets/CRT-icons/CRT-AppStore.png store/google-play/pictures
//
// The numbers are the piece of the screenshot: x, y, width and height, in its pixels from the top left.
// ###########################################################################################
import AppKit
import Foundation

let args = CommandLine.arguments
guard args.count == 8, let x = Double(args[2]), let y = Double(args[3]), let pieceWidth = Double(args[4]), let pieceHeight = Double(args[5]) else {
    print("usage: feature-graphic.swift <screenshot> <x> <y> <width> <height> <icon> <out folder>")
    exit(1)
}

func picture(_ path: String) -> CGImage {
    guard let image = NSImage(contentsOfFile: path)?.cgImage(forProposedRect: nil, context: nil, hints: nil) else {
        print("cannot read \(path)"); exit(1)
    }
    return image
}

func canvas(_ width: Int, _ height: Int, alpha: CGImageAlphaInfo = .noneSkipLast) -> CGContext {
    CGContext(data: nil, width: width, height: height, bitsPerComponent: 8, bytesPerRow: 0,
              space: CGColorSpace(name: CGColorSpace.sRGB)!, bitmapInfo: alpha.rawValue)!
}

func save(_ context: CGContext, _ name: String) {
    let path = (args[7] as NSString).appendingPathComponent(name)
    let rep = NSBitmapImageRep(cgImage: context.makeImage()!)
    try! rep.representation(using: .png, properties: [:])!.write(to: URL(fileURLWithPath: path))
    print(path)
}

func color(_ hex: Int, _ alpha: CGFloat = 1) -> NSColor {
    NSColor(srgbRed: CGFloat((hex >> 16) & 0xFF) / 255, green: CGFloat((hex >> 8) & 0xFF) / 255, blue: CGFloat(hex & 0xFF) / 255, alpha: alpha)
}

let W: CGFloat = 1024, H: CGFloat = 500
let context = canvas(Int(W), Int(H))
NSGraphicsContext.current = NSGraphicsContext(cgContext: context, flipped: false)
context.interpolationQuality = .high

// The icon's ground: dark blue, lighter in the middle - the two colors of the Android icon's own
// (Resources/drawable/icon_ground.xml), as the two pictures stand together on the app's page.
NSGradient(starting: color(0x34405F), ending: color(0x141824))!.draw(in: NSRect(x: 0, y: 0, width: W, height: H), relativeCenterPosition: NSPoint(x: 0, y: 0.1))

// The piece of the board, a card with rounded corners at the right.
guard let piece = picture(args[1]).cropping(to: CGRect(x: x, y: y, width: pieceWidth, height: pieceHeight)) else {
    print("the piece is outside the screenshot"); exit(1)
}
let card = NSRect(x: 524, y: 60, width: 420, height: 380)
let edge = NSBezierPath(roundedRect: card, xRadius: 18, yRadius: 18)
context.saveGState()
context.setShadow(offset: CGSize(width: 0, height: -6), blur: 24, color: color(0x000000, 0.45).cgColor)
NSColor.white.setFill()
edge.fill()
context.restoreGState()
context.saveGState()
edge.addClip()
// Filling the card, whatever the piece's shape.
let scale = max(card.width / CGFloat(piece.width), card.height / CGFloat(piece.height))
let size = NSSize(width: CGFloat(piece.width) * scale, height: CGFloat(piece.height) * scale)
context.draw(piece, in: NSRect(x: card.midX - size.width / 2, y: card.midY - size.height / 2, width: size.width, height: size.height))
context.restoreGState()

// The words, left of it.
let lines = NSMutableParagraphStyle()
lines.lineBreakMode = .byWordWrapping
let words = NSMutableAttributedString(string: "Repair classic computers\n", attributes: [
    .font: NSFont.systemFont(ofSize: 50, weight: .bold), .foregroundColor: color(0xFFFFFF), .paragraphStyle: lines])
let more = NSMutableParagraphStyle()
more.paragraphSpacingBefore = 16
words.append(NSAttributedString(string: "Schematics, components and oscilloscope baselines at the workbench", attributes: [
    .font: NSFont.systemFont(ofSize: 25, weight: .regular), .foregroundColor: color(0xD5DCF0), .paragraphStyle: more]))
let room = NSSize(width: 384, height: H)
let height = ceil(words.boundingRect(with: room, options: [.usesLineFragmentOrigin, .usesFontLeading]).height)
words.draw(with: NSRect(x: 92, y: (H - height) / 2, width: room.width, height: height), options: [.usesLineFragmentOrigin, .usesFontLeading])
save(context, "feature-graphic.png")

let icon = canvas(512, 512, alpha: .premultipliedLast)
icon.interpolationQuality = .high
icon.draw(picture(args[6]), in: CGRect(x: 0, y: 0, width: 512, height: 512))
save(icon, "icon-512.png")
