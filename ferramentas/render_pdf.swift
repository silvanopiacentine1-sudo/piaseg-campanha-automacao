import PDFKit
import AppKit
let a = CommandLine.arguments
let doc = PDFDocument(url: URL(fileURLWithPath: a[1]))!
let out = a[2]
for i in 0..<doc.pageCount {
    let p = doc.page(at: i)!
    let r = p.bounds(for: .mediaBox)
    let esc: CGFloat = 1.0
    let img = NSImage(size: NSSize(width: r.width*esc, height: r.height*esc))
    img.lockFocus()
    NSColor.white.set(); NSRect(x:0,y:0,width:r.width*esc,height:r.height*esc).fill()
    let ctx = NSGraphicsContext.current!.cgContext
    ctx.scaleBy(x: esc, y: esc)
    p.draw(with: .mediaBox, to: ctx)
    img.unlockFocus()
    let rep = NSBitmapImageRep(data: img.tiffRepresentation!)!
    try! rep.representation(using: .png, properties: [:])!.write(to: URL(fileURLWithPath: "\(out)_p\(i+1).png"))
}
