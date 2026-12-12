import Foundation
import PDFKit
// usage: lines <in.pdf>  → page, top-of-line y from page top (pt), text
let doc = PDFDocument(url: URL(fileURLWithPath: CommandLine.arguments[1]))!
print("pages \(doc.pageCount)")
for i in 0..<doc.pageCount {
  let page = doc.page(at: i)!
  let h = page.bounds(for: .mediaBox).height
  guard let sel = page.selection(for: page.bounds(for: .mediaBox)) else { print("p\(i + 1) (empty)"); continue }
  let lines = sel.selectionsByLine()
  if lines.isEmpty { print("p\(i + 1) (empty)") }
  for l in lines { let b = l.bounds(for: page); print(String(format: "p%d top=%.2f %@", i + 1, h - b.maxY, l.string ?? "")) }
}
