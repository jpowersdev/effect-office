// Hebrew only: Quartz does not say which letters an Arabic font with separate dots draws.
import CoreGraphics
import CoreText
import Foundation
let args = CommandLine.arguments
for f in args[2...] { CTFontManagerRegisterFontsForURL(URL(fileURLWithPath: f) as CFURL, .process, nil) }
var box = CGRect(x: 0, y: 0, width: 612, height: 792)
let ctx = CGContext(URL(fileURLWithPath: args[1]) as CFURL, mediaBox: &box, nil)!
func draw(_ text: String, _ font: String, _ y: CGFloat, _ rtl: Bool) {
  let f = CTFontCreateWithName(font as CFString, 12, nil)
  var dir: CTWritingDirection = rtl ? .rightToLeft : .leftToRight
  let st = CTParagraphStyleCreate([CTParagraphStyleSetting(spec: .baseWritingDirection, valueSize: MemoryLayout<CTWritingDirection>.size, value: &dir)], 1)
  let a = NSAttributedString(string: text, attributes: [NSAttributedString.Key(kCTFontAttributeName as String): f, NSAttributedString.Key(kCTParagraphStyleAttributeName as String): st])
  ctx.textPosition = CGPoint(x: 50, y: y)
  CTLineDraw(CTLineCreateWithAttributedString(a), ctx)
}
ctx.beginPDFPage(nil)
draw("דוח שבועי של יחידה (מחלקה פנימית) הוכן ביום.", "NotoSansHebrew-Regular", 730, true)
draw("שָׁלוֹם לְכֻלָּם", "NotoSansHebrew-Regular", 700, true)
ctx.endPDFPage(); ctx.closePDF()
