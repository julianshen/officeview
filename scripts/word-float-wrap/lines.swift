import Foundation
import PDFKit
// usage: lines <in.pdf>  → per line: page, top of the line's text selection from the page top, its left and right x (pt), text
let doc = PDFDocument(url: URL(fileURLWithPath: CommandLine.arguments[1]))!
print("pages \(doc.pageCount)")
for i in 0..<doc.pageCount {
  let page = doc.page(at: i)!
  let h = page.bounds(for: .mediaBox).height
  guard let sel = page.selection(for: page.bounds(for: .mediaBox)) else { continue }
  for l in sel.selectionsByLine() {
    let b = l.bounds(for: page)
    print(String(format: "p%d top=%.2f left=%.2f right=%.2f %@", i + 1, h - b.maxY, b.minX, b.maxX, l.string ?? ""))
  }
}
