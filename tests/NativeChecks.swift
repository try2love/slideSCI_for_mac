import Foundation
import CoreGraphics
import ImageIO

@main
struct NativeChecks {
    static func main() throws {
        let out = URL(fileURLWithPath:CommandLine.arguments[1])
        func expect(_ ok:Bool,_ label:String) throws { guard ok else { throw Problem(label) }; print(label) }
        let original = ["a%b","a\tb","a\r\nb","", "图📷"]
        try expect(unpack(pack(original)) == original,"字段编码往返")
        let objects: [[String:Any]] = [["id":12, "hasTextFrame":true], ["id":15, "hasTextFrame":false]]
        let proposed: [[String:Any]] = [
            ["kind":"move","id":12,"x":1.5,"y":30],["kind":"resize","id":12,"width":15,"height":0],
            ["kind":"fontColor","id":12,"color":"#1122ee"],["kind":"replace","id":15,"text":"x"],
            ["kind":"fill","id":78,"color":"FFFFFF"],["kind":"fontSize","id":12,"size":true],
            ["kind":"add","text":"x\ty\n甲"],["kind":"resize","id":15,"width":200,"height":150]
        ]
        let edits = assistantEdits(proposed,objects:objects).map { $0.fields }
        try expect(edits == [["move","12","1.5","30"],["fontColor","12","1122EE"],["add","0","x\ty\n甲"],["resize","15","200","150"]],"AI 修改校验与逐项预览使用同一组操作")
        let base = out.appendingPathComponent("gray.png")
        try writeRGBA([40,40,40,255,180,180,180,255],2,1,to:base)
        let red=out.appendingPathComponent("red.png"),green=out.appendingPathComponent("green.png")
        try colorize(readImage(base),rgb:[255,0,0],previousPeak:255,to:red)
        try colorize(readImage(base),rgb:[0,255,0],previousPeak:255,to:green)
        let rp=try raster(readImage(red),width:2,height:1)
        try expect(rp == [40,0,0,255,180,0,0,255],"伪彩逐像素强度")
        let merged=out.appendingPathComponent("merge.png")
        try merge([red,green],to:merged)
        let pixels=try raster(readImage(merged),width:2,height:1)
        try expect(pixels == [40,40,0,255,180,180,0,255],"通道合并逐像素结果")
        try merge([red,red],to:merged)
        let saturated=try raster(readImage(merged),width:2,height:1)
        try expect(saturated[4]==255,"通道饱和相加")
        let input=out.appendingPathComponent("calibrated.tiff")
        let staged=unpack(try importPicked([input],in:out))
        try expect(staged.count==5 && Double(staged[3])==4 && Double(staged[4])==8,"读取 OME-TIFF 实际物理视野")
        let mapped=try raster(readImage(URL(fileURLWithPath:staged[1])),width:2,height:2)
        try expect([mapped[0],mapped[4],mapped[8],mapped[12]].sorted() == [0,85,171,255],"16 位 TIFF 映射为 8 位强度")
        let config="4|8|0.5|0|0|3|3|14|FFFFFF|1|1|1|AABBCC"
        let alt=try metadata("writeMetadata",["原图路径：/a.tif","4","8",config,"手动设置"])
        try expect(alt.contains("原图路径：/a.tif") && unpack(try metadata("readFov",[alt]))==["4.0","8.0"],"FOV 与来源兼容 Windows 替代文字")
        let restored=try metadata("readScale",[alt,"4","8"]).components(separatedBy:"|")
        try expect(restored.count==13 && restored[2]=="0.5" && restored[12]=="AABBCC","往返 Windows 比例尺设置")
        let tex = try mathSVG(#"\frac{a_1}{\sqrt{b}}"#,in:out)
        let xml=try XMLDocument(contentsOf:URL(fileURLWithPath:tex),options:[])
        try expect(xml.rootElement()?.localName=="svg" && !(try xml.nodes(forXPath:"//*[local-name()='path']")).isEmpty,"MathJax 离线矢量公式")
        let md = "# 标题\n\n正文 **加粗** 和 $x^2$ [链接](https://example.com)\n\n| A | B |\n|---|---|\n| 2 | 3 |\n\n~~~python\nprint(1)\n~~~\n\n$$\\frac{a}{b}$$"
        let path=try makeMarkdown(md,in:out,dark:true)
        let url=URL(fileURLWithPath:path)
        let list=String(decoding:try runTool(URL(fileURLWithPath:"/usr/bin/unzip"),["-Z1",path]),as:UTF8.self)
        let slides=list.components(separatedBy:.newlines).filter{$0.range(of:"^ppt/slides/slide[0-9]+[.]xml$",options:.regularExpression) != nil}
        var all=""
        for slide in slides {all += String(decoding:try unzipPart(url,slide),as:UTF8.self)}
        try expect(slides.count==5 && all.contains("m:oMath") && all.contains("<a:tbl>") && all.contains("hlinkClick") && all.contains("print") && all.contains("1E1E1E") && all.contains("Menlo"),"Markdown 顺序、原生 Office 公式、表格、链接和代码")
        for separator in ["\r", "\r\n", "\n"] {
            let source = "# 科研结果" + separator + "**结果显著**，公式 $x=\\frac{a}{b}$。"
            let converted = try contentCommand(["textboxToRichText",out.path,"0",source])
            let names = String(decoding:try runTool(URL(fileURLWithPath:"/usr/bin/unzip"),["-Z1",converted]),as:UTF8.self)
            try expect(names.contains("ppt/slides/slide2.xml"),"文本框换行分离标题和正文 " + separator.debugDescription)
            let body = String(decoding:try unzipPart(URL(fileURLWithPath:converted),"ppt/slides/slide2.xml"),as:UTF8.self)
            try expect(body.contains("结果显著") && body.contains("m:oMath") && !body.contains("科研结果"),"正文保留文字与可编辑公式")
        }
        let assets=out.appendingPathComponent("library-source-"+UUID().uuidString)
        let imported=out.appendingPathComponent("library-target-"+UUID().uuidString)
        let folder=assets.appendingPathComponent("显微 图🌟")
        try fm.createDirectory(at:folder,withIntermediateDirectories:true)
        try fm.createDirectory(at:imported,withIntermediateDirectories:true)
        let assetName="三对象版式.pptx",previewName="三对象版式.png"
        try fm.copyItem(at:url,to:folder.appendingPathComponent(assetName))
        try fm.copyItem(at:red,to:folder.appendingPathComponent(previewName))
        let archive=out.appendingPathComponent("library-"+UUID().uuidString+".zip")
        try exportAssetArchive(assets,to:archive)
        try importAssetArchive(archive,to:imported,in:out)
        let roundtrip=imported.appendingPathComponent(archive.deletingPathExtension().lastPathComponent).appendingPathComponent("显微 图🌟")
        try expect(try Data(contentsOf:roundtrip.appendingPathComponent(assetName)) == Data(contentsOf:url),"中文、空格和 Emoji 素材包导入保留 PPTX 原字节")
        try expect(try Data(contentsOf:roundtrip.appendingPathComponent(previewName)) == Data(contentsOf:red),"素材包导入保留 PNG 预览原字节")
        let legacy=out.appendingPathComponent("legacy-library-"+UUID().uuidString+".zip")
        _ = try runTool(URL(fileURLWithPath:"/usr/bin/zip"),["-q","-r",legacy.path,".","-i","*.pptx","*.png"],in:assets)
        try importAssetArchive(legacy,to:imported,in:out)
        let legacyFile=imported.appendingPathComponent(legacy.deletingPathExtension().lastPathComponent).appendingPathComponent("显微 图🌟").appendingPathComponent(assetName)
        try expect(try Data(contentsOf:legacyFile) == Data(contentsOf:url),"兼容旧版导出的中文素材包")
        let snap = out.appendingPathComponent("fixture.pptx")
        do {
            let pairs=try originalMedia(snap,slide:1,ids:["37"])
            try expect(pairs.count==1 && pairs[0].1 == Data(contentsOf:out.appendingPathComponent("media-expected.png")),"原图提取不重编码并按演示顺序映射")
        }
    }
}
