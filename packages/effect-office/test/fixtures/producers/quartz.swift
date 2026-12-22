// Produces quartz.pdf with macOS Quartz (CGPDFContext + CoreText). See README.md.
// Usage: swift quartz.swift <out.pdf> <NotoSans_400Regular.ttf> <NotoSans_700Bold.ttf>
import CoreGraphics
import CoreText
import Foundation

let args = CommandLine.arguments
let outURL = URL(fileURLWithPath: args[1]) as CFURL
for font in args[2...3] {
  CTFontManagerRegisterFontsForURL(URL(fileURLWithPath: font) as CFURL, .process, nil)
}
var box = CGRect(x: 0, y: 0, width: 612, height: 792)
let info: [CFString: Any] = [kCGPDFContextTitle: "Weekly Timecard Report — Unit 4B", kCGPDFContextCreator: "quartz.swift"]
let ctx = CGContext(outURL, mediaBox: &box, info as CFDictionary)!

func draw(_ text: String, _ x: CGFloat, _ y: CGFloat, bold: Bool = false, size: CGFloat = 10) {
  let font = CTFontCreateWithName((bold ? "NotoSans-Bold" : "NotoSans-Regular") as CFString, size, nil)
  let attributed = NSAttributedString(string: text, attributes: [NSAttributedString.Key(kCTFontAttributeName as String): font])
  let line = CTLineCreateWithAttributedString(attributed)
  ctx.textPosition = CGPoint(x: x, y: y)
  CTLineDraw(line, ctx)
}

ctx.beginPDFPage(nil)
draw("Weekly Timecard Report — Unit 4B", 50, 730, bold: true, size: 16)
draw("This “official” summary covers the efficient staffing workflow for the affiliated office.", 50, 700)
draw("Overtime is flagged at 40 hours; café credits are shown in €.", 50, 686)
let widths: [CGFloat] = [120, 50, 50, 50, 50, 60]
let table = [
  ["Employee", "Role", "Mon", "Tue", "Wed", "Total"],
  ["José Núñez", "RN", "8.0", "12.0", "8.0", "28.0"],
  ["Zoë Müller", "LPN", "12.0", "12.0", "12.0", "36.0"],
  ["Ana O’Brien", "CNA", "4.5", "8.0", "0.0", "12.5"],
  ["Søren Ødegård", "RN", "12.0", "8.0", "12.0", "32.0"],
]
var y: CGFloat = 650
for (r, row) in table.enumerated() {
  var x: CGFloat = 50
  for (i, cell) in row.enumerated() {
    draw(cell, x, y, bold: r == 0)
    x += widths[i]
  }
  y -= 16
}
// A rotated, scaled line exercises the text matrix and the CTM.
ctx.saveGState()
ctx.translateBy(x: 300, y: 300)
ctx.rotate(by: .pi / 4)
draw("Rotated note", 0, 0, size: 14)
ctx.restoreGState()
draw("Brand® and Trademark™ are placeholders · Page 1", 50, 60, size: 8)
ctx.endPDFPage()

ctx.beginPDFPage(nil)
draw("Second page: final figures — signed off by the floor manager. Total hours: 108.5.", 50, 730)
ctx.endPDFPage()
ctx.closePDF()
