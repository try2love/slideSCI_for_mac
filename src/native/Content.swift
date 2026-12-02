import AppKit
import JavaScriptCore

private typealias Node = [String: Any]

private func markdownBlocks(_ markdown: String, at dir: URL) throws -> Node {
    let pandoc = kit.appendingPathComponent("pandoc")
    let data = try runTool(pandoc, ["--sandbox","-f","markdown+tex_math_dollars+task_lists+pipe_tables+raw_html","-t","json"],in: dir,input: Data(markdown.utf8))
    guard var doc = try JSONSerialization.jsonObject(with: data) as? Node, let blocks = doc["blocks"] as? [Node] else { throw Problem("无法识别 Markdown。") }
    // Each fragment gets a slide in the temporary transfer document. VBA places the
    // fragments in source order on the user's current slide.
    func localContent(_ obj: Any) -> Any {
        if var node = obj as? Node {
            if node["t"] as? String == "Image", let c = node["c"] as? [Any], c.count == 3, let link = c[2] as? [String],
               !(link.first ?? "").hasPrefix("data:image/") { return ["t":"Span","c":[["",[],[]],c[1]]] as Node }
            if let content = node["c"] { node["c"] = localContent(content) }
            return node
        }
        if let nodes = obj as? [Any] { return nodes.map(localContent) }
        return obj
    }
    var output: [Node] = [], styles: [String] = []
    for var block in blocks {
        let t = block["t"] as? String
        if t == "HorizontalRule" { continue }
        if t=="Header",let c=block["c"] as? [Any],let level=c.first as? Int { styles.append("Header"+String(level)) }
        else { styles.append(t ?? "") }
        if t == "Header", let c = block["c"] as? [Any], c.count == 3 {
            block = ["t":"Para","c":[["t":"Strong","c":c[2]]]]
        } else if t == "RawBlock", let c = block["c"] as? [String], c.count == 2,
                  c[1].trimmingCharacters(in: .whitespacesAndNewlines).hasPrefix("<svg") {
            let xml = try XMLDocument(xmlString: c[1], options: [.nodeLoadExternalEntitiesNever])
            guard xml.rootElement()?.localName == "svg" else { throw Problem("无效的 SVG。") }
            let unsafe = try xml.nodes(forXPath: "//*[local-name()='script' or local-name()='foreignObject'] | //@*[starts-with(local-name(),'on') or (local-name()='href' and not(starts-with(.,'#')))]")
            guard unsafe.isEmpty else { throw Problem("SVG 包含脚本或外部资源。") }
            let uri = "data:image/svg+xml;base64," + xml.xmlData.base64EncodedString()
            block = ["t":"Para","c":[["t":"Image","c":[["",[],[]],[],[uri,""]]]]]
        }
        if !output.isEmpty { output.append(["t":"HorizontalRule"]) }
        output.append(localContent(block) as! Node)
    }
    guard !output.isEmpty else { throw Problem("请输入要插入的内容。") }
    doc["meta"] = Node(); doc["blocks"] = output; doc["slidesciStyles"] = styles
    return doc
}

func makeMarkdown(_ input: String, in dir: URL, dark: Bool) throws -> String {
    var document = try markdownBlocks(input, at: dir)
    let styles = document.removeValue(forKey:"slidesciStyles") as? [String] ?? []
    let target = dir.appendingPathComponent(UUID().uuidString + ".pptx")
    let style = dark ? "breezedark" : "pygments"
    _ = try runTool(kit.appendingPathComponent("pandoc"),["--sandbox","-f","json","-t","pptx","--slide-level=1","--syntax-highlighting=" + style,"-o",target.path],in:dir,input:try JSONSerialization.data(withJSONObject: document))
    try styleFragments(in:target,styles:styles,dark:dark,work:dir)
    return target.path
}

private func styleFragments(in deck:URL, styles:[String], dark:Bool, work:URL) throws {
    let stage=work.appendingPathComponent(UUID().uuidString)
    try fm.createDirectory(at:stage.appendingPathComponent("ppt/slides"),withIntermediateDirectories:true)
    defer {try? fm.removeItem(at:stage)}
    let a="http://schemas.openxmlformats.org/drawingml/2006/main"
    func drawing(_ body:String) throws ->XMLElement {
        try XMLElement(xmlString:body)
    }
    func fill(_ color:String) throws -> XMLElement {
        try drawing("<a:solidFill xmlns:a=\""+a+"\"><a:srgbClr val=\""+color+"\"/></a:solidFill>")
    }
    var changed:[String]=[]
    for (i,style) in styles.enumerated() {
        guard style=="CodeBlock" || style=="BlockQuote" || style.hasPrefix("Header") || style=="Table" else {continue}
        let path="ppt/slides/slide"+String(i+1)+".xml"
        let doc=try XMLDocument(data:unzipPart(deck,path),options:[.nodeLoadExternalEntitiesNever])
        if style=="Table" {
            for case let props as XMLElement in try doc.nodes(forXPath:"//*[local-name()='tcPr']") {
                for edge in ["lnL","lnR","lnT","lnB"].reversed() {
                    for prior in try props.nodes(forXPath:"./*[local-name()='"+edge+"']") {prior.detach()}
                    props.insertChild(try drawing("<a:"+edge+" xmlns:a=\""+a+"\" w=\"12700\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:"+edge+">"),at:0)
                }
            }
        } else {
            for case let props as XMLElement in try doc.nodes(forXPath:"//*[local-name()='sp']/*[local-name()='spPr']") {
                if style=="CodeBlock" {props.addChild(try fill(dark ? "1E1E1E":"FFFFFF"))}
                if style=="BlockQuote" {props.addChild(try drawing("<a:ln xmlns:a=\""+a+"\" w=\"12700\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln>"))}
            }
            if style=="CodeBlock" || style.hasPrefix("Header") {
                for case let run as XMLElement in try doc.nodes(forXPath:"//*[local-name()='txBody']/*[local-name()='p']/*[local-name()='r']") {
                    let prop:XMLElement
                    if let existing=try run.nodes(forXPath:"./*[local-name()='rPr']").first as? XMLElement {prop=existing}
                    else {prop=try drawing("<a:rPr xmlns:a=\""+a+"\"/>");run.insertChild(prop,at:0)}
                    prop.removeAttribute(forName:"sz")
                    let size=style=="CodeBlock" ? 1400:max(1600,3000-200*(Int(style.dropFirst(6)) ?? 1))
                    prop.addAttribute(XMLNode.attribute(withName:"sz",stringValue:String(size)) as! XMLNode)
                    if style=="CodeBlock" {
                        if (try prop.nodes(forXPath:"./*[local-name()='solidFill']")).isEmpty {prop.insertChild(try fill(dark ? "E8E8E8":"222222"),at:0)}
                        for latin in try prop.nodes(forXPath:"./*[local-name()='latin']") {latin.detach()}
                        prop.addChild(try drawing("<a:latin xmlns:a=\""+a+"\" typeface=\"Menlo\"/>"))
                    }
                }
            }
        }
        try doc.xmlData.write(to:stage.appendingPathComponent(path));changed.append(path)
    }
    if !changed.isEmpty { _=try runTool(URL(fileURLWithPath:"/usr/bin/zip"),["-q",deck.path]+changed,in:stage) }
}

private func stripDelimiters(_ source: String) -> String {
    let text = source.trimmingCharacters(in: .whitespacesAndNewlines)
    for (start,end) in [("$$","$$"),("\\[","\\]"),("\\(","\\)"),("$","$")] {
        if text.hasPrefix(start), text.hasSuffix(end), text.count >= start.count + end.count {
            return String(text.dropFirst(start.count).dropLast(end.count))
        }
    }
    return text
}

func mathSVG(_ input: String, in dir: URL) throws -> String {
    guard let engine = JSContext() else { throw Problem("无法启动公式转换。") }
    var error: String?
    engine.exceptionHandler = { _, value in error = value?.toString() }
    engine.evaluateScript(try String(contentsOf: kit.appendingPathComponent("mathjax-svg.min.js"), encoding: .utf8))
    let latex = stripDelimiters(input)
    let rendered = engine.objectForKeyedSubscript("slideSciToSvg")?.call(withArguments: [latex,true])?.toString() ?? ""
    if let error = error { throw Problem(error) }
    guard let document = try? XMLDocument(xmlString: rendered,options:[.nodeLoadExternalEntitiesNever]),
          let svg = document.rootElement(), svg.localName == "svg", (try svg.nodes(forXPath: ".//*[@data-mml-node='merror']")).isEmpty else { throw Problem("请输入有效的 LaTeX 公式。") }
    if let vb = svg.attribute(forName:"viewBox")?.stringValue?.split(separator:" ").compactMap({Double($0)}), vb.count == 4, vb[2] > 0, vb[3] > 0 {
        svg.attribute(forName:"width")?.stringValue = String(vb[2] * 0.024) + "pt"
        svg.attribute(forName:"height")?.stringValue = String(vb[3] * 0.024) + "pt"
    }
    let url = dir.appendingPathComponent(UUID().uuidString + ".svg")
    try document.xmlData.write(to: url); return url.path
}

func contentCommand(_ args:[String]) throws -> String {
    guard args.count == 4 else { throw Problem("转换参数不完整。") }
    let kind = args[0], dir = URL(fileURLWithPath:args[1]), dark = args[2] == "1", existing = args[3]
    if kind == "textboxToRichText" {
        let markdown = existing.replacingOccurrences(of:"\r\n",with:"\n").replacingOccurrences(of:"\r",with:"\n")
        return try makeMarkdown(markdown, in: dir, dark: dark)
    }
    let titles = ["insertMarkdown":"插入 Markdown", "insertLatexSvg":"输入 LaTeX 公式", "insertEquationButton":"插入 LaTeX 文字", "insertCodeBlockButton":"插入代码块"]
    var fields: [Field] = [.editor("内容",existing)]
    let languages = ["matlab","python","r","javascript","html","css","csharp","fortran","text"]
    if kind == "insertCodeBlockButton" { fields.append(.menu("代码语言", languages, 0)) }
    guard let values = Form(titles[kind] ?? "插入",fields).run() else { return "" }
    let source = values[0]; guard !source.trimmingCharacters(in:.whitespacesAndNewlines).isEmpty else { return "" }
    if kind == "insertLatexSvg" { return pack([try mathSVG(source,in:dir),source]) }
    var markdown = source
    if kind == "insertEquationButton" { markdown = "$$\n" + stripDelimiters(source) + "\n$$" }
    if kind == "insertCodeBlockButton" {
        let fence = String(repeating:"~",count:(source.components(separatedBy: CharacterSet(charactersIn:"~").inverted).map(\.count).max() ?? 0) + 4)
        markdown = fence + languages[Int(values[1])!] + "\n" + source + "\n" + fence
    }
    let output=try makeMarkdown(markdown,in:dir,dark:dark)
    if kind=="insertEquationButton" {
        let doc=try XMLDocument(data:unzipPart(URL(fileURLWithPath:output),"ppt/slides/slide1.xml"),options:[.nodeLoadExternalEntitiesNever])
        guard !(try doc.nodes(forXPath:"//*[local-name()='oMath']")).isEmpty else {throw Problem("此公式未能转换成可编辑数学式，可通过「插入LaTeX SVG」保留排版。")}
    }
    return output
}
