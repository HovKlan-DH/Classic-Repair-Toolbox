// ###########################################################################################
// THE APP STORE SCREENSHOTS WITH A CAPTION (version 1.1.0; owner decision, 2026-12-17): each plain
// screenshot drawn smaller under a short line saying what it shows, and a smaller line under that,
// on the desktop CRT's dark background (#201C1A) in its text colour (#E8E0DA) - the first three
// pictures are all most people see of a product page, and a plain screen does not say what is
// special about it.
//
// The captions and their order are store/screenshots/captions.txt: one line a picture, the upload
// order top to bottom, so the pictures are rearranged by moving lines and running this again.
// Every caption of a set is given the same room, so the screenshots sit at the same height on
// every picture. The pictures are written as RGB without an alpha channel, as Apple asks, named
// 01-component.png, 02-pins-dark.png ... in the captions' order; the folder's old pictures are
// deleted first, so a picture taken out of the captions does not stay behind.
//
//   swift tools/store-screenshots/caption.swift store/screenshots/captions.txt store/screenshots \
//       store/screenshots/captioned/iphone 1206 2622      # the iPhone box (medium display)
//   swift tools/store-screenshots/caption.swift store/screenshots/captions.txt store/screenshots/ipad \
//       store/screenshots/captioned/ipad 2064 2752        # the iPad 13" box
//
// A last number, when given, is how round the screenshot's corners are, as a share of its width -
// for Google Play's (android.sh), as an iPhone's corners cut off the clock in Android's status bar.
// ###########################################################################################
import AppKit
import Foundation

struct Caption {
    let name: String
    let headline: String
    let subline: String
}

let args = CommandLine.arguments
let cornerShare: CGFloat? = args.count == 7 ? Double(args[6]).map { CGFloat($0) } : nil
guard args.count == 6 || cornerShare != nil, let width = Int(args[4]), let height = Int(args[5]) else {
    print("usage: caption.swift <captions.txt> <screenshot folder> <out folder> <width> <height> [corner share, such as 0.05]")
    exit(1)
}
let captionsPath = args[1], sourceFolder = args[2], outFolder = args[3]

let captions: [Caption] = try! String(contentsOfFile: captionsPath, encoding: .utf8)
    .split(separator: "\n", omittingEmptySubsequences: true)
    .map { $0.trimmingCharacters(in: .whitespaces) }
    .filter { !$0.isEmpty && !$0.hasPrefix("#") }
    .map { line in
        let parts = line.split(separator: "|", omittingEmptySubsequences: false).map { $0.trimmingCharacters(in: .whitespaces) }
        guard parts.count == 3 else { print("not <name> | <headline> | <subline>: \(line)"); exit(1) }
        return Caption(name: parts[0], headline: parts[1], subline: parts[2])
    }

// The desktop CRT's dark theme (CRT.Mobile's Themes/Resources.axaml): Bg, Fg, and the frame round a
// screenshot in its Card_Bg's lighter neighbour, so a white screenshot's edge shows on the dark.
func colour(_ hex: Int, _ alpha: CGFloat = 1) -> NSColor {
    NSColor(srgbRed: CGFloat((hex >> 16) & 0xFF) / 255, green: CGFloat((hex >> 8) & 0xFF) / 255,
            blue: CGFloat(hex & 0xFF) / 255, alpha: alpha)
}
let background = colour(0x201C1A)
let text = colour(0xE8E0DA)
let quieter = colour(0xE8E0DA, 0.72)
let frame = colour(0x4A403A)

let W = CGFloat(width), H = CGFloat(height)
let side = (W * 0.07).rounded()
let headlineSize = min(W * 0.066, H * 0.036).rounded()
let sublineSize = (headlineSize * 0.52).rounded()
let textWidth = W - 2 * side

let centred: NSParagraphStyle = {
    let style = NSMutableParagraphStyle()
    style.alignment = .center
    style.lineBreakMode = .byWordWrapping
    return style
}()

func attributed(_ string: String, size: CGFloat, weight: NSFont.Weight, colour: NSColor) -> NSAttributedString {
    NSAttributedString(string: string, attributes: [
        .font: NSFont.systemFont(ofSize: size, weight: weight),
        .foregroundColor: colour,
        .paragraphStyle: centred,
    ])
}

func heightOf(_ string: NSAttributedString) -> CGFloat {
    ceil(string.boundingRect(with: NSSize(width: textWidth, height: .greatestFiniteMagnitude),
                             options: [.usesLineFragmentOrigin, .usesFontLeading]).height)
}

let top = (H * 0.05).rounded()
let between = (sublineSize * 0.7).rounded()
let gap = (H * 0.035).rounded()
let bottom = (H * 0.035).rounded()

// The same room for every caption of the set: its tallest.
let room = captions.map { caption in
    heightOf(attributed(caption.headline, size: headlineSize, weight: .bold, colour: text)) + between
        + heightOf(attributed(caption.subline, size: sublineSize, weight: .regular, colour: quieter))
}.max() ?? 0

let manager = FileManager.default
try? manager.createDirectory(atPath: outFolder, withIntermediateDirectories: true)
for old in (try? manager.contentsOfDirectory(atPath: outFolder)) ?? [] where old.hasSuffix(".png") {
    try! manager.removeItem(atPath: (outFolder as NSString).appendingPathComponent(old))
}

for (index, caption) in captions.enumerated() {
    let sourcePath = (sourceFolder as NSString).appendingPathComponent("\(caption.name).png")
    guard let screenshot = NSImage(contentsOfFile: sourcePath),
          let shot = screenshot.cgImage(forProposedRect: nil, context: nil, hints: nil) else {
        print("cannot read \(sourcePath)"); exit(1)
    }

    let space = CGColorSpace(name: CGColorSpace.sRGB)!
    let context = CGContext(data: nil, width: width, height: height, bitsPerComponent: 8, bytesPerRow: 0,
                            space: space, bitmapInfo: CGImageAlphaInfo.noneSkipLast.rawValue)!
    NSGraphicsContext.saveGraphicsState()
    NSGraphicsContext.current = NSGraphicsContext(cgContext: context, flipped: false)

    background.setFill()
    NSRect(x: 0, y: 0, width: W, height: H).fill()

    // The caption, from the top down (AppKit's y goes up from the bottom).
    let headline = attributed(caption.headline, size: headlineSize, weight: .bold, colour: text)
    let subline = attributed(caption.subline, size: sublineSize, weight: .regular, colour: quieter)
    let headlineHeight = heightOf(headline), sublineHeight = heightOf(subline)
    let captionTop = H - top - (room - headlineHeight - between - sublineHeight) / 2
    headline.draw(with: NSRect(x: side, y: captionTop - headlineHeight, width: textWidth, height: headlineHeight),
                  options: [.usesLineFragmentOrigin, .usesFontLeading])
    subline.draw(with: NSRect(x: side, y: captionTop - headlineHeight - between - sublineHeight, width: textWidth,
                              height: sublineHeight),
                 options: [.usesLineFragmentOrigin, .usesFontLeading])

    // The screenshot, whole, as large as fits under the caption, its corners rounded as the screen's.
    let boxHeight = H - top - room - gap - bottom
    let boxWidth = W - 2 * side
    let scale = min(boxWidth / CGFloat(shot.width), boxHeight / CGFloat(shot.height))
    let shotWidth = (CGFloat(shot.width) * scale).rounded(), shotHeight = (CGFloat(shot.height) * scale).rounded()
    let shotRect = NSRect(x: ((W - shotWidth) / 2).rounded(), y: bottom + ((boxHeight - shotHeight) / 2).rounded(),
                          width: shotWidth, height: shotHeight)
    let tall = shot.height > shot.width && Double(shot.height) / Double(shot.width) > 1.6
    let corner = (shotWidth * (cornerShare ?? (tall ? 0.12 : 0.03))).rounded()
    let outline = NSBezierPath(roundedRect: shotRect.insetBy(dx: -3, dy: -3), xRadius: corner + 3, yRadius: corner + 3)
    frame.setFill()
    outline.fill()
    NSGraphicsContext.saveGraphicsState()
    NSBezierPath(roundedRect: shotRect, xRadius: corner, yRadius: corner).addClip()
    context.interpolationQuality = .high
    context.draw(shot, in: shotRect)
    NSGraphicsContext.restoreGraphicsState()

    NSGraphicsContext.restoreGraphicsState()
    // "3-baseline" is written as 03-baseline.png: the screenshot's own number is its place in the plain
    // set, and this set's place is the captions' order.
    let shortName = caption.name.replacingOccurrences(of: "^[0-9]+-", with: "", options: .regularExpression)
    let outPath = (outFolder as NSString).appendingPathComponent(String(format: "%02d-%@.png", index + 1, shortName))
    let rep = NSBitmapImageRep(cgImage: context.makeImage()!)
    try! rep.representation(using: .png, properties: [:])!.write(to: URL(fileURLWithPath: outPath))
    print(outPath)
}
