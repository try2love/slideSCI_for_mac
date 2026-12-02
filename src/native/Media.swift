import AppKit
import ImageIO
import PDFKit
import UniformTypeIdentifiers

func png(_ image: CGImage, to url: URL) throws {
    guard let dst = CGImageDestinationCreateWithURL(url as CFURL, UTType.png.identifier as CFString, 1, nil) else { throw Problem("无法创建 PNG。") }
    CGImageDestinationAddImage(dst,image,nil)
    guard CGImageDestinationFinalize(dst) else { throw Problem("PNG 保存失败。") }
}

func readImage(_ url: URL) throws -> CGImage {
    guard let src = CGImageSourceCreateWithURL(url as CFURL,nil), let image = CGImageSourceCreateImageAtIndex(src,0,nil) else { throw Problem("无法读取图片：" + url.lastPathComponent) }
    return image
}

private let videoExtensions = ["mp4","m4v","mov","webm","avi","wmv","asf","mpg","mpeg","mpe"]

private func pixelField(_ url: URL) -> [String] {
    guard let source = CGImageSourceCreateWithURL(url as CFURL,nil), let info = CGImageSourceCopyPropertiesAtIndex(source,0,nil) as? [String:Any],
          let tags = info[kCGImagePropertyTIFFDictionary as String] as? [String:Any], let w = info[kCGImagePropertyPixelWidth as String] as? Double, let h = info[kCGImagePropertyPixelHeight as String] as? Double else { return ["",""] }
    let desc = tags[kCGImagePropertyTIFFImageDescription as String] as? String ?? ""
    func unit(_ s: String) -> Double? {
        switch s.lowercased() { case "μm","µm","um","micron","microns","micrometer":return 1; case "nm":return 0.001; case "mm":return 1000; case "cm":return 10000; case "m":return 1e6; case "in","inch":return 25400; default:return nil }
    }
    if desc.contains("OME"), let xml = try? XMLDocument(xmlString:desc,options:[.nodeLoadExternalEntitiesNever]),
       let pixels = (try? xml.nodes(forXPath:"//*[local-name()='Pixels']").first) as? XMLElement,
       let x = Double(pixels.attribute(forName:"PhysicalSizeX")?.stringValue ?? ""), let y = Double(pixels.attribute(forName:"PhysicalSizeY")?.stringValue ?? ""),
       let ux = unit(pixels.attribute(forName:"PhysicalSizeXUnit")?.stringValue ?? "μm"), let uy = unit(pixels.attribute(forName:"PhysicalSizeYUnit")?.stringValue ?? "μm"), x > 0, y > 0 {
        return [String(x*ux*w),String(y*uy*h)]
    }
    let fields = desc.components(separatedBy:.newlines).reduce(into:[String:String]()) { d,line in
        let parts = line.split(separator:"=",maxSplits:1).map(String.init); if parts.count == 2 { d[parts[0].lowercased()] = parts[1] }
    }
    let standard = tags[kCGImagePropertyTIFFResolutionUnit as String] as? Int
    guard let factor = unit(fields["unit"] ?? (standard == 2 ? "in" : standard == 3 ? "cm" : "")) else { return ["",""] }
    if let x = Double(fields["pixelwidth"] ?? ""), let y = Double(fields["pixelheight"] ?? ""), x>0,y>0 { return [String(w*x*factor),String(h*y*factor)] }
    guard let x = tags[kCGImagePropertyTIFFXResolution as String] as? Double, let y = tags[kCGImagePropertyTIFFYResolution as String] as? Double, x>0,y>0 else { return ["",""] }
    return [String(w*factor/x),String(h*factor/y)]
}

func importPicked(_ urls: [URL], in dir: URL) throws -> String {
    try urls.map { source in
        let ext = source.pathExtension.lowercased(), isVideo = videoExtensions.contains(ext)
        let tiff = ["tif","tiff"].contains(ext)
        let decoded = tiff ? try readImage(source) : nil
        let convert = decoded?.bitsPerComponent == 16
        let dest = dir.appendingPathComponent(UUID().uuidString).appendingPathExtension(convert ? "png" : ext)
        if let decoded = decoded, convert { try convert16(decoded,to:dest) } else { try fm.copyItem(at:source,to:dest) }
        return pack([source.path,dest.path,isVideo ? "video" : "image"] + (tiff ? pixelField(source) : ["",""]))
    }.joined(separator:"\n")
}

func convert16(_ image: CGImage, to dest: URL) throws {
    let w = image.width, h = image.height, gray = image.colorSpace?.model == .monochrome
    let channels = gray ? 1 : 4
    let space = gray ? CGColorSpaceCreateDeviceGray() : CGColorSpaceCreateDeviceRGB()
    var values = [UInt16](repeating:0,count:w*h*channels)
    let alpha = gray ? CGImageAlphaInfo.none : CGImageAlphaInfo.premultipliedLast
    try values.withUnsafeMutableBytes { buf in
        guard let ctx = CGContext(data:buf.baseAddress,width:w,height:h,bitsPerComponent:16,bytesPerRow:w*channels*2,space:space,bitmapInfo:alpha.rawValue | CGBitmapInfo.byteOrder16Little.rawValue) else { throw Problem("无法解码 16 位 TIFF。") }
        ctx.draw(image,in:CGRect(x:0,y:0,width:w,height:h))
    }
    let colors = gray ? 1 : 3
    if !gray {
        for i in stride(from:0,to:values.count,by:4) where values[i+3] > 0 && values[i+3] < 65535 {
            for c in 0..<3 { values[i+c] = UInt16(min(65535,Int(values[i+c])*65535/Int(values[i+3]))) }
        }
    }
    var low = 65535, high = 0, count = 0
    for i in stride(from:0,to:values.count,by:channels) where gray || values[i+3] > 0 {
        for c in 0..<colors { let n = Int(values[i+c]); low = min(low,n); high = max(high,n); count += 1 }
    }
    var floor = Double(low), ceiling = Double(max(low+1,high))
    if high > low {
        var bins = [Int](repeating:0,count:256)
        for i in stride(from:0,to:values.count,by:channels) where gray || values[i+3] > 0 {
            for c in 0..<colors { bins[min(255,(Int(values[i+c])-low)*256/(high-low))] += 1 }
        }
        let occupied = bins.indices.filter { bins[$0] > count/5000 && bins[$0] <= count/10 }
        if let a = occupied.first, let b = occupied.last, b > a {
            floor = Double(low) + Double(a) * Double(high-low)/256; ceiling = Double(low) + Double(b) * Double(high-low)/256
        }
    }
    var bytes = [UInt8](repeating:0,count:w*h*4)
    for i in 0..<(w*h) {
        for c in 0..<3 { bytes[4*i+c] = UInt8(max(0,min(255,Int(((Double(values[i*channels+(gray ? 0 : c)])-floor)*256/(ceiling-floor+1)).rounded(.toNearestOrEven))))) }
        bytes[4*i+3] = gray ? 255 : UInt8((Int(values[4*i+3])+128)/257)
    }
    try writeRGBA(bytes,w,h,to:dest)
}

func unzipPart(_ deck: URL, _ part: String) throws -> Data {
    try runTool(URL(fileURLWithPath:"/usr/bin/unzip"),["-p",deck.path,part])
}

func originalMedia(_ deck: URL, slide: Int, ids: [String]) throws -> [(String,Data)] {
    func xml(_ path: String) throws -> XMLDocument { try XMLDocument(data:unzipPart(deck,path),options:[.nodeLoadExternalEntitiesNever]) }
    func resolve(_ part: String, _ id: String) throws -> String {
        let path = URL(fileURLWithPath:"/" + part)
        let relPath = String(path.deletingLastPathComponent().appendingPathComponent("_rels/" + path.lastPathComponent + ".rels").path.dropFirst())
        let rels = try xml(relPath).nodes(forXPath:"//*[local-name()='Relationship']").compactMap { $0 as? XMLElement }
        guard let r = rels.first(where:{ $0.attribute(forName:"Id")?.stringValue == id }),r.attribute(forName:"TargetMode")?.stringValue != "External",let target = r.attribute(forName:"Target")?.stringValue else { throw Problem("图片没有内嵌媒体。") }
        if target.hasPrefix("/") { return String(target.dropFirst()) }
        return String(path.deletingLastPathComponent().appendingPathComponent(target).standardizedFileURL.path.dropFirst())
    }
    func attr(_ node:XMLElement,_ name:String) -> String? { node.attributes?.first(where:{$0.localName == name})?.stringValue }
    let ordered = try xml("ppt/presentation.xml").nodes(forXPath:"//*[local-name()='sldIdLst']/*[local-name()='sldId']")
    guard slide > 0,slide <= ordered.count,let s = ordered[slide-1] as? XMLElement,
        let rId = s.attributes?.first(where:{$0.localName == "id" && $0.prefix != nil && $0.prefix != ""})?.stringValue else { throw Problem("找不到当前页。") }
    let part = try resolve("ppt/presentation.xml",rId), doc = try xml(part)
    return try ids.map { id in
        guard Int(id) != nil,let pic = try doc.nodes(forXPath:"//*[local-name()='pic'][*[local-name()='nvPicPr']/*[local-name()='cNvPr' and @id='" + id + "']]").first as? XMLElement else { throw Problem("所选对象没有可导出的原图。") }
        var image: XMLElement?
        for name in ["svgBlip","blip"] {
            if let match = try pic.nodes(forXPath:".//*[local-name()='" + name + "']").first as? XMLElement { image = match; break }
        }
        guard let image = image, let rid = attr(image,"embed") else { throw Problem("图片没有内嵌原文件。") }
        let media = try resolve(part,rid)
        let name = (try pic.nodes(forXPath:"./*[local-name()='nvPicPr']/*[local-name()='cNvPr']").first as? XMLElement)?.attribute(forName:"name")?.stringValue ?? "图片"
        let safe = URL(fileURLWithPath:name).lastPathComponent.replacingOccurrences(of:":",with:"-")
        let ext = URL(fileURLWithPath:media).pathExtension
        let fileName = (safe as NSString).pathExtension.lowercased() == ext.lowercased() ? safe : safe + "." + ext
        return (fileName,try unzipPart(deck,media))
    }
}

func unusedFile(_ directory: URL, _ name: String, reserved: Set<URL> = []) -> URL {
    let original = directory.appendingPathComponent(name), base = original.deletingPathExtension(), ext = original.pathExtension
    var url = original, n = 2
    while fm.fileExists(atPath:url.path) || reserved.contains(url) {
        url = base.deletingLastPathComponent().appendingPathComponent(base.lastPathComponent + " (\(n))").appendingPathExtension(ext); n += 1
    }
    return url
}

private final class ExportDialog: NSObject {
    private let format=NSPopUpButton(), dpi=NSPopUpButton(), perPage=NSButton(checkboxWithTitle:"每页导出为单独的 PDF 文件",target:nil,action:nil)
    private let dpiGroup=NSBox(), options=NSView()
    private var ranges:[NSButton]=[], dialog:ToolDialog!
    override init() {
        super.init()
        let content=NSView(frame:NSRect(x:0,y:0,width:360,height:260))
        content.widthAnchor.constraint(equalToConstant:360).isActive=true;content.heightAnchor.constraint(equalToConstant:260).isActive=true
        let range=NSBox(frame:NSRect(x:0,y:156,width:360,height:104));range.title="导出范围";content.addSubview(range)
        let radio=NSView(frame:NSRect(x:0,y:0,width:336,height:78));range.contentView=radio
        for (index,title) in ["当前页","选中的页面","全部页面"].enumerated() {
            let button=NSButton(radioButtonWithTitle:title,target:self,action:#selector(selectRange(_:)))
            button.tag=index;button.state=index==0 ? .on:.off;button.frame=NSRect(x:6,y:50-CGFloat(index)*24,width:310,height:22)
            radio.addSubview(button);ranges.append(button)
        }
        let formatGroup=NSBox(frame:NSRect(x:0,y:84,width:360,height:66));formatGroup.title="导出格式";content.addSubview(formatGroup)
        let box=NSView(frame:NSRect(x:0,y:0,width:336,height:40));formatGroup.contentView=box
        format.addItems(withTitles:["PNG","JPG","BMP","PDF"]);format.frame=NSRect(x:4,y:6,width:328,height:26)
        format.target=self;format.action = #selector(formatChanged);box.addSubview(format)
        dpiGroup.frame=NSRect(x:0,y:10,width:360,height:66);dpiGroup.title="分辨率 (DPI)";content.addSubview(dpiGroup)
        options.frame=NSRect(x:0,y:0,width:336,height:40);dpiGroup.contentView=options
        dpi.addItems(withTitles:["96","150","300","600"]);dpi.selectItem(at:2);dpi.frame=NSRect(x:4,y:6,width:328,height:26);options.addSubview(dpi)
        perPage.frame=NSRect(x:12,y:32,width:336,height:24);perPage.isHidden=true;content.addSubview(perPage)
        dialog=ToolDialog("导出设置",content:content)
    }
    @objc private func selectRange(_ sender:NSButton) {for button in ranges {button.state=button==sender ? .on:.off}}
    @objc private func formatChanged() {let pdf=format.indexOfSelectedItem==3;dpiGroup.isHidden=pdf;perPage.isHidden = !pdf}
    func run()->[String]? {
        guard dialog.run()==0 else {return nil}
        return [String(ranges.firstIndex(where:{$0.state == .on}) ?? 0),String(format.indexOfSelectedItem),String(dpi.indexOfSelectedItem),perPage.state == .on ? "1":"0"]
    }
}

func mediaCommand(_ op:String,_ a:[String]) throws -> String {
    switch op {
    case "clipboardFiles":
        let board = NSPasteboard.general
        let types = board.types ?? []
        guard types.contains(.fileURL), !types.contains(where:{ $0.rawValue.lowercased().contains("powerpoint") }),
              let urls = board.readObjects(forClasses:[NSURL.self],options:[.urlReadingFileURLsOnly:true]) as? [URL], !urls.isEmpty else { return "" }
        let supported = Set(["png","jpg","jpeg","tif","tiff","gif","bmp","svg","heic"] + videoExtensions)
        guard urls.allSatisfy({ $0.isFileURL && supported.contains($0.pathExtension.lowercased()) && fm.isReadableFile(atPath:$0.path) }) else { return "" }
        return pack(urls.map(\.path))
    case "stageFiles":
        return try importPicked(unpack(a[0]).map{URL(fileURLWithPath:$0)},in:URL(fileURLWithPath:a[1]))
    case "pickMedia":
        let urls = chooseFiles("插入图片或视频",extensions:["png","jpg","jpeg","tif","tiff","gif","bmp","svg","heic"]+videoExtensions,many:true)
        return try importPicked(urls,in:URL(fileURLWithPath:a[0]))
    case "reveal":
        guard fm.fileExists(atPath:a[0]) else { throw Problem("原文件已移动或无法访问：" + a[0]) }
        NSWorkspace.shared.activateFileViewerSelecting([URL(fileURLWithPath:a[0])]); return ""
    case "copyOriginal","exportOriginal":
        guard a.count == 4, let slide = Int(a[1]) else { throw Problem("缺少图片选区。") }
        let list = try originalMedia(URL(fileURLWithPath:a[0]),slide:slide,ids:a[2].components(separatedBy:","))
        if op == "copyOriginal", let (name,data) = list.first {
            guard let type = UTType(filenameExtension:(name as NSString).pathExtension) else { throw Problem("无法识别原图格式。") }
            let pb = NSPasteboard.general; pb.clearContents(); pb.setData(data,forType:.init(type.identifier))
            if type != .png, let image = NSImage(data:data), let rep = image.tiffRepresentation { pb.setData(rep,forType:.tiff) }
        } else if list.count == 1, let (name,data) = list.first {
            if let url = saveFile("导出原图",name) { try data.write(to:url,options:.atomic) }
        } else if let folder = chooseFolder("导出原图") {
            for (name,data) in list { try data.write(to:unusedFile(folder,name),options:.withoutOverwriting) }
        }
        return ""
    case "exportOptions":
        let formats = ["PNG","JPG","BMP","PDF"]
        let f = ExportDialog()
        guard var v = f.run(), let folder = chooseFolder("选择导出文件夹") else { return "" }
        v[1] = formats[Int(v[1])!]; v[2] = ["96","150","300","600"][Int(v[2])!]
        return pack(v+[folder.path])
    case "deliverPages":
        guard a.count == 8 else { throw Problem("导出参数不完整。") }
        let dir = URL(fileURLWithPath:a[0]), out = URL(fileURLWithPath:a[1])
        let indices = a[2].components(separatedBy:",").compactMap(Int.init), format = a[3], base = URL(fileURLWithPath:a[5]).deletingPathExtension().lastPathComponent
        if format == "PDF" {
            guard let doc = PDFDocument(url:dir.appendingPathComponent("all.pdf")), doc.pageCount == Int(a[7]) else { throw Problem("导出 PDF 的页数与演示文稿不一致。") }
            let combined = PDFDocument()
            for i in indices {
                guard let page = doc.page(at:i-1) else { throw Problem("PDF 中缺少所选页面。") }
                if a[4] == "1" {
                    let single = PDFDocument(); single.insert(page,at:0)
                    guard single.write(to:unusedFile(out,base+"-\(i).pdf")) else { throw Problem("PDF 写入失败。") }
                } else { combined.insert(page,at:combined.pageCount) }
            }
            if a[4] != "1", !combined.write(to:unusedFile(out,base+".pdf")) { throw Problem("PDF 写入失败。") }
        } else {
            for i in indices {
                let name = "slide-\(i)." + format.lowercased()
                let src = dir.appendingPathComponent(name), target = unusedFile(out,base+"-\(i)."+format.lowercased())
                try fm.copyItem(at:src,to:target)
            }
        }
        return ""
    default: throw Problem("未知的媒体操作。")
    }
}
