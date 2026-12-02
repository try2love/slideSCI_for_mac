import AppKit
import CoreGraphics

func writeRGBA(_ pixels: [UInt8], _ w: Int, _ h: Int, to url: URL) throws {
    guard let provider = CGDataProvider(data:Data(pixels) as CFData),
        let image = CGImage(width:w,height:h,bitsPerComponent:8,bitsPerPixel:32,bytesPerRow:w*4,
            space:CGColorSpaceCreateDeviceRGB(),bitmapInfo:CGBitmapInfo(rawValue:CGImageAlphaInfo.last.rawValue),
            provider:provider,decode:nil,shouldInterpolate:false,intent:.defaultIntent) else { throw Problem("无法写入通道图像。") }
    try png(image,to:url)
}

func raster(_ image: CGImage, width: Int, height: Int) throws -> [UInt8] {
    var data = [UInt8](repeating:0,count:width*height*4)
    try data.withUnsafeMutableBytes { buffer in
        guard let ctx = CGContext(data:buffer.baseAddress,width:width,height:height,bitsPerComponent:8,bytesPerRow:width*4,
            space:CGColorSpaceCreateDeviceRGB(),bitmapInfo:CGImageAlphaInfo.premultipliedLast.rawValue) else { throw Problem("无法读取通道像素。") }
        ctx.interpolationQuality = .high
        ctx.draw(image,in:CGRect(x:0,y:0,width:width,height:height))
    }
    return data
}

let colorNames = ["绿","红","蓝","灰","青","品红","黄","自定义"]
let palette = ["00FF00","FF0000","0000FF","FFFFFF","00FFFF","FF00FF","FFFF00"]

func components(_ text:String) throws -> [Int] {
    let hex = text.trimmingCharacters(in:CharacterSet(charactersIn:"# "))
    guard hex.count == 6,let n = Int(hex,radix:16) else { throw Problem("颜色请使用六位十六进制 RGB 值。") }
    return [n >> 16,(n >> 8) & 255,n & 255]
}

func colorize(_ input: CGImage, rgb: [Int], previousPeak: Int, to path: URL) throws {
    var data = try raster(input,width:input.width,height:input.height)
    let peak = (1...255).contains(previousPeak) ? previousPeak : 255
    for i in stride(from:0,to:data.count,by:4) {
        let alpha = Int(data[i+3])
        guard alpha > 0 else { continue }
        let greatest = Int(max(data[i],data[i+1],data[i+2]))
        let unassociated = min(255,(greatest*255+alpha/2)/alpha)
        let value = min(255,(unassociated*255+peak/2)/peak)
        for c in 0..<3 { data[i+c] = UInt8(value*rgb[c]/255) }
    }
    try writeRGBA(data,input.width,input.height,to:path)
}

func merge(_ urls:[URL],to path:URL) throws {
    guard (2...7).contains(urls.count) else { throw Problem("合并通道需要 2 至 7 张图片。") }
    let base = try readImage(urls[0]), w = base.width, h = base.height
    var sum = [UInt8](repeating:0,count:w*h*4)
    for u in urls {
        let img = try readImage(u), pixels = try raster(img,width:w,height:h)
        for i in stride(from:0,to:sum.count,by:4) {
            for c in 0..<3 { sum[i+c] = UInt8(min(255,Int(sum[i+c])+Int(pixels[i+c]))) }
            sum[i+3] = 255
        }
    }
    try writeRGBA(sum,w,h,to:path)
}

private final class RegionView: NSView {
    let photo: NSImage
    var area: CGRect
    private var start = CGPoint.zero
    private var original = CGRect.zero
    private var moving = false, resizing = false
    init(_ image: NSImage, initial: CGRect) {
        photo = image; area = initial
        let size = image.size, scale = min(430 / max(1,size.width),240 / max(1,size.height))
        super.init(frame:CGRect(origin:.zero,size:CGSize(width:size.width*scale,height:size.height*scale)))
        widthAnchor.constraint(equalToConstant:frame.width).isActive = true
        heightAnchor.constraint(equalToConstant:frame.height).isActive = true
    }
    required init?(coder: NSCoder) { fatalError() }
    override var isFlipped: Bool { true }
    override func draw(_ rect: NSRect) {
        photo.draw(in:bounds,from:.zero,operation:.sourceOver,fraction:1,respectFlipped:true,hints:nil)
        let r = CGRect(x:area.minX*bounds.width,y:area.minY*bounds.height,width:area.width*bounds.width,height:area.height*bounds.height)
        NSColor.systemRed.setStroke(); let line = NSBezierPath(rect:r); line.lineWidth=2; line.stroke()
        NSColor.white.setFill(); NSBezierPath(rect:CGRect(x:r.maxX-4,y:r.maxY-4,width:8,height:8)).fill()
    }
    private func unit(_ e:NSEvent) -> CGPoint {
        let p = convert(e.locationInWindow,from:nil)
        return CGPoint(x:min(1,max(0,p.x/bounds.width)),y:min(1,max(0,p.y/bounds.height)))
    }
    override func mouseDown(with e:NSEvent) {
        start = unit(e); original=area
        resizing = abs(start.x-area.maxX)*bounds.width < 9 && abs(start.y-area.maxY)*bounds.height < 9
        moving = area.contains(start) && !resizing
    }
    override func mouseDragged(with e:NSEvent) {
        let p = unit(e)
        if moving {
            area.origin = CGPoint(x:min(1-area.width,max(0,original.minX+p.x-start.x)),y:min(1-area.height,max(0,original.minY+p.y-start.y)))
        } else {
            let anchor = resizing ? original.origin : start
            area = CGRect(x:min(anchor.x,p.x),y:min(anchor.y,p.y),width:abs(anchor.x-p.x),height:abs(anchor.y-p.y))
        }
        needsDisplay=true
    }
}

private final class ScalePreview: NSView {
    let image:NSImage
    let points:CGSize, full:CGSize
    var values:[String]=[] { didSet { needsDisplay=true } }
    init(image:NSImage, points:CGSize, full:CGSize) {
        self.image=image; self.points=points; self.full=full
        let scale=min(285/max(points.width,1),255/max(points.height,1))
        super.init(frame:CGRect(x:0,y:0,width:points.width*scale,height:points.height*scale))
        widthAnchor.constraint(equalToConstant:frame.width).isActive=true
        heightAnchor.constraint(equalToConstant:frame.height).isActive=true
    }
    required init?(coder:NSCoder) { fatalError() }
    override var isFlipped:Bool {true}
    override func draw(_ dirtyRect:NSRect) {
        image.draw(in:bounds,from:.zero,operation:.sourceOver,fraction:1,respectFlipped:true,hints:nil)
        guard values.count>=13,let fw=Double(values[0]),let fh=Double(values[1]),
            let amount=Double(values[2]),amount>0,let thickness=Double(values[6]),let size=Double(values[7]),
            let rgb=try? components(values[8]),let ink=try? components(values[12]) else {return}
        let u=Int(values[3]) ?? 0, corner=Int(values[5]) ?? 3, vertical=values[4]=="1"
        let scale=bounds.width/max(1,points.width), units=["μm","nm","mm","cm","m","in"]
        guard (vertical ? fh : fw)>0 else {return}
        let length=amount * [1.0,0.001,1000,10000,1000000,25400][u] * (vertical ? full.height/fh : full.width/fw)
        let w=(vertical ? thickness:length)*scale, h=(vertical ? length:thickness)*scale
        let margin=min(8,min(points.width,points.height)*0.04)*scale, right=corner>=2,bottom=corner%2==1
        let x=right ? bounds.width-margin-w:margin,y=bottom ? bounds.height-margin-h:margin
        func color(_ c:[Int])->NSColor {NSColor(srgbRed:CGFloat(c[0])/255,green:CGFloat(c[1])/255,blue:CGFloat(c[2])/255,alpha:1)}
        color(rgb).setFill();NSBezierPath(rect:CGRect(x:x,y:y,width:w,height:h)).fill()
        if values[9]=="1" {
            let label=NSAttributedString(string:values[2]+" "+units[u],attributes:[.font:NSFont.systemFont(ofSize:max(1,size*scale),weight:values[10]=="1" ? .bold:.regular),.foregroundColor:color(ink)])
            let t=label.size(),gap=3*scale
            let tx=vertical ? (right ? x-gap-t.width : x+w+gap):(right ? x+w-t.width:x)
            let ty=vertical ? (bottom ? y+h-t.height:y):(bottom ? y-gap-t.height:y+h+gap)
            label.draw(at:CGPoint(x:tx,y:ty))
        }
    }
}

private final class ColorDialog: NSObject {
    let image=NSImageView(), choice=NSPopUpButton(), custom=NSColorWell()
    let keep=NSButton(checkboxWithTitle:"保留原图，在右侧生成伪彩图",target:nil,action:nil)
    let same=NSButton(checkboxWithTitle:"应用颜色到全部图片",target:nil,action:nil)
    var onChange:(([String])->Void)?
    private var dialog:ToolDialog!
    init(ordinal:Int,keepOriginal:Bool,photo:NSImage) {
        super.init()
        let content=NSStackView();content.orientation = .vertical;content.alignment = .leading;content.spacing=12
        let info=NSTextField(labelWithString:"当前图片：第 \(ordinal+1) 张");info.font = .systemFont(ofSize:13);content.addArrangedSubview(info)
        choice.addItems(withTitles:colorNames);choice.selectItem(at:ordinal%7);choice.target=self;choice.action = #selector(changed)
        choice.widthAnchor.constraint(equalToConstant:120).isActive=true
        custom.color = .white;custom.target=self;custom.action = #selector(customChanged)
        custom.widthAnchor.constraint(equalToConstant:42).isActive=true;custom.heightAnchor.constraint(equalToConstant:24).isActive=true
        let row=NSStackView(views:[NSTextField(labelWithString:"颜色"),choice,NSTextField(labelWithString:"自定义颜色"),custom,same]);row.spacing=10
        content.addArrangedSubview(row)
        image.image=photo;image.imageScaling = .scaleProportionallyUpOrDown;image.wantsLayer=true;image.layer?.backgroundColor=NSColor(white:0.125,alpha:1).cgColor
        image.widthAnchor.constraint(equalToConstant:604).isActive=true;image.heightAnchor.constraint(equalToConstant:320).isActive=true
        content.addArrangedSubview(image);keep.state=keepOriginal ? .on:.off;content.addArrangedSubview(keep)
        dialog=ToolDialog("伪彩设置",content:content)
    }
    var values:[String] {
        let color=custom.color.usingColorSpace(.sRGB) ?? .white
        let hex=String(format:"%02X%02X%02X",Int((color.redComponent*255).rounded()),Int((color.greenComponent*255).rounded()),Int((color.blueComponent*255).rounded()))
        return [String(choice.indexOfSelectedItem),hex,keep.state == .on ? "1":"0",same.state == .on ? "1":"0"]
    }
    @objc func changed() {onChange?(values)}
    @objc private func customChanged() {choice.selectItem(at:7);changed()}
    func run()->[String]? {dialog.run()==0 ? values:nil}
}

func imagingCommand(_ op:String,_ a:[String]) throws -> String {
    switch op {
    case "color":
        let file = URL(fileURLWithPath:a[0]), source = try readImage(file)
        let prior = Int(a[1]) ?? 255, ordinal = Int(a[2]) ?? 0
        var color = a[3], keep = a[4], same = a[5]
        if color.isEmpty {
            guard let preview = NSImage(contentsOf:file) else { throw Problem("无法预览图片。") }
            let f = ColorDialog(ordinal:ordinal,keepOriginal:keep=="1",photo:preview)
            let ratio = min(1,604/Double(source.width),320/Double(source.height))
            let pw=max(1,Int(Double(source.width)*ratio)), ph=max(1,Int(Double(source.height)*ratio))
            let pixels=try raster(source,width:pw,height:ph)
            f.onChange = { values in
                let index=Int(values[0]) ?? 0
                guard let rgb=try? components(index==7 ? values[1] : palette[index]) else { return }
                var new=pixels
                for i in stride(from:0,to:new.count,by:4) {
                    let intensity=min(255,(Int(max(pixels[i],pixels[i+1],pixels[i+2]))*255+max(1,prior)/2)/max(1,prior))
                    for c in 0..<3 {new[i+c]=UInt8(intensity*rgb[c]/255)}
                }
                if let provider=CGDataProvider(data:Data(new) as CFData),
                   let cg=CGImage(width:pw,height:ph,bitsPerComponent:8,bitsPerPixel:32,bytesPerRow:pw*4,space:CGColorSpaceCreateDeviceRGB(),bitmapInfo:CGBitmapInfo(rawValue:CGImageAlphaInfo.premultipliedLast.rawValue),provider:provider,decode:nil,shouldInterpolate:true,intent:.defaultIntent) {
                    f.image.image=NSImage(cgImage:cg,size:NSSize(width:pw,height:ph))
                }
            }
            f.changed()
            guard let v=f.run() else { return "" }
            let choice=Int(v[0])!; color=choice==7 ? v[1] : palette[choice]; keep=v[2]; same=v[3]
        }
        let rgb = try components(color), out=file.deletingLastPathComponent().appendingPathComponent(UUID().uuidString+".png")
        try colorize(source,rgb:rgb,previousPeak:prior,to:out)
        return pack([out.path,color,keep,same,String(rgb.max() ?? 255)])
    case "merge":
        guard let out=a.first else { throw Problem("缺少通道。") }
        try merge(a.dropFirst().map { URL(fileURLWithPath:$0) },to:URL(fileURLWithPath:out)); return out
    case "chooseZoom":
        let ids=a[0].components(separatedBy:",")
        guard let v=Form("制作放大图",[.menu("当前放大图",["添加新放大图"]+ids.indices.map{"放大图 "+String($0+1)},1)]).run(),let index=Int(v[0]) else {return ""}
        return index==0 ? "new" : ids[index-1]
    case "zoom":
        guard let photo=NSImage(contentsOfFile:a[0]) else { throw Problem("无法读取放大图预览。") }
        let values = a.count > 1 ? a[1].components(separatedBy:",").compactMap(Double.init) : []
        let initial = values.count == 4 ? CGRect(x:values[0],y:values[1],width:values[2],height:values[3]) : CGRect(x:0.25,y:0.25,width:0.4,height:0.4)
        let preview = RegionView(photo,initial:initial)
        let form = Form("制作放大图",[.menu("放置位置",["右侧","左侧","上侧","下侧"],Int(a[2]) ?? 0),.number("描边宽度 (pt)",a[3],0.1...20),.color("描边颜色",a[4]),.toggle("添加辅助线",a[5]=="1")],detail:"拖动框选区域，拖动框内移动，拖动右下角调整大小。",extra:preview)
        guard let config=form.run() else { return "" }
        _ = try components(config[2])
        let r=preview.area
        guard r.width>0.001,r.height>0.001 else { throw Problem("请框选一个有面积的区域。") }
        let src=try readImage(URL(fileURLWithPath:a[0]))
        let rect=CGRect(x:r.minX*CGFloat(src.width),y:r.minY*CGFloat(src.height),width:r.width*CGFloat(src.width),height:r.height*CGFloat(src.height)).integral
        guard let crop=src.cropping(to:rect) else { throw Problem("无法裁剪该区域。") }
        let out=URL(fileURLWithPath:a[0]).deletingLastPathComponent().appendingPathComponent(UUID().uuidString+".png")
        try png(crop,to:out)
        return pack([out.path,[r.minX,r.minY,r.width,r.height].map{String(Double($0))}.joined(separator:",")]+config)
    case "scaleBar":
        let corners=["左上","左下","右上","右下"]
        var config = a[0].components(separatedBy:"|")
        if config.count==12 { config.append(config[8]) }
        guard a.count==6, config.count==13, let photo=NSImage(contentsOfFile:a[1]),let w=Double(a[2]),let h=Double(a[3]),let fullW=Double(a[4]),let fullH=Double(a[5]) else { throw Problem("比例尺设置不完整。") }
        let preview=ScalePreview(image:photo,points:CGSize(width:w,height:h),full:CGSize(width:fullW,height:fullH))
        let f=Form("比例尺设置",[.number("原图视野宽 (μm)",config[0],0...1e12),.number("原图视野高 (μm)",config[1],0...1e12),.number("标尺长度",config[2],0...1e12),.menu("单位",["μm","nm","mm","cm","m","in"],Int(config[3]) ?? 0),.menu("方向",["水平","垂直"],Int(config[4]) ?? 0),.menu("位置",corners,Int(config[5]) ?? 3),.number("厚度 (pt)",config[6],0.1...200),.number("字号 (pt)",config[7],1...400),.color("标尺颜色",config[8]),.toggle("显示文字",config[9]=="1"),.toggle("文字加粗",config[10]=="1"),.toggle("与图片编组",config[11]=="1"),.color("文字颜色",config[12])],extra:preview,sidePreview:true)
        f.onChange = { preview.values=$0 }; f.updatePreview()
        guard let v=f.run() else { return "" }
        guard (Double(v[v[4]=="1" ? 1:0]) ?? 0)>0 || Double(v[2])==0 else { throw Problem("请填写标尺方向上的物理视野尺寸。") }
        _ = try components(v[8]); return v.joined(separator:"|")
    default: throw Problem("未知的图片操作。")
    }
}

private let fovPrefix="FOV（SlideSCI）："
private let scalePrefixes=["比例尺（SlideSCI）：","标尺（SlideSCI）："]

func metadata(_ op:String,_ a:[String]) throws -> String {
    let lines=a[0].components(separatedBy:.newlines)
    func record(_ prefixes:[String])->[String:Any] {
        for line in lines.reversed() {
            if let prefix=prefixes.first(where:{line.hasPrefix($0)}),
               let json=try? JSONSerialization.jsonObject(with:Data(line.dropFirst(prefix.count).utf8)) as? [String:Any] { return json }
        }
        return [:]
    }
    func unit(_ name:String)->Double {
        switch name.replacingOccurrences(of:"µ",with:"μ").lowercased() {
        case "nm":return 0.001; case "mm":return 1000; case "cm":return 10000;case "in":return 25400;case "m":return 1e6;case "μm","um":return 1;default:return 0
        }
    }
    func encode(_ obj:[String:Any]) throws -> String { String(decoding:try JSONSerialization.data(withJSONObject:obj,options:[.sortedKeys]),as:UTF8.self) }
    if op=="readFov" {
        let saved=record([fovPrefix]), factor=unit(saved["Unit"] as? String ?? "μm")
        return pack(["Width","Height"].map { String(((saved[$0] as? NSNumber)?.doubleValue ?? 0)*factor) })
    }
    if op=="readScale" {
        let r=record(scalePrefixes)
        guard !r.isEmpty else {return ""}
        let vert=(r["Vertical"] as? Bool ?? false)
        let u = r["LengthUnit"] as? String ?? "μm"
        let n = (r[vert ? "HeightMicrometers" : "WidthMicrometers"] as? NSNumber)?.doubleValue ?? 50
        let units=["μm","nm","mm","cm","m","in"]
        let idx=units.firstIndex(of:u) ?? 0
        func hex(_ v:Any?) -> String { String(format:"%06X",(v as? NSNumber)?.intValue.isolatedRGB ?? 0xffffff) }
        var result=Array(a.dropFirst())
        result += [String(n/max(0.001,unit(units[idx]))),String(idx),vert ? "1":"0",String(r["Corner"] as? Int ?? 3),String(r["ThicknessPoints"] as? Double ?? 3),String(r["FontSize"] as? Double ?? 14),hex(r["BarColorArgb"]),(r["ShowText"] as? Bool ?? true) ? "1":"0",(r["Bold"] as? Bool ?? true) ? "1":"0",(r["GroupWithImage"] as? Bool ?? true) ? "1":"0",hex(r["FontColorArgb"])]
        return result.joined(separator:"|")
    }
    let w=Double(a[1]) ?? 0,h=Double(a[2]) ?? 0
    var keep=lines.filter{!$0.hasPrefix(fovPrefix)}
    if w>0 || h>0 {keep.append(fovPrefix + (try encode(["Width":w,"Height":h,"Unit":"μm","Source":a.count>4 ? a[4]:"手动设置"])))}
    if a.count>3, !a[3].isEmpty {
        let conf=a[3].components(separatedBy:"|")
        if conf.count>=13 {
            keep.removeAll { line in scalePrefixes.contains(where:{line.hasPrefix($0)}) }
            let u=["μm","nm","mm","cm","m","in"][Int(conf[3]) ?? 0],n=(Double(conf[2]) ?? 0)*unit(u)
            func argb(_ s:String)->Int {Int(Int32(bitPattern:0xff000000 | UInt32(s.replacingOccurrences(of:"#",with:""),radix:16)!))}
            let params:[String:Any]=["Vertical":conf[4]=="1","WidthMicrometers":n,"HeightMicrometers":n,"LengthUnit":u,"ThicknessPoints":Double(conf[6]) ?? 3,"ShowText":conf[9]=="1","FontSize":Double(conf[7]) ?? 14,"BarColorArgb":argb(conf[8]),"FontColorArgb":argb(conf[12]),"Bold":conf[10]=="1","Corner":Int(conf[5]) ?? 3,"GroupWithImage":conf[11]=="1"]
            keep.append(scalePrefixes[0]+(try encode(params)))
        }
    }
    return keep.filter{!$0.isEmpty}.joined(separator:"\n")
}

private extension Int { var isolatedRGB:Int {self & 0xffffff} }
