import AppKit
import UniformTypeIdentifiers

struct Problem: LocalizedError {
    let message: String
    init(_ message: String) { self.message = message }
    var errorDescription: String? { message }
}

let fm = FileManager.default
let kit = Bundle.main.bundleURL.pathExtension == "app"
    ? Bundle.main.bundleURL.deletingLastPathComponent()
    : URL(fileURLWithPath: CommandLine.arguments[0]).standardizedFileURL.deletingLastPathComponent()

func pack(_ values: [String]) -> String {
    values.map { $0.replacingOccurrences(of: "%", with: "%25")
        .replacingOccurrences(of: "\r", with: "%0D").replacingOccurrences(of: "\n", with: "%0A")
        .replacingOccurrences(of: "\t", with: "%09") }.joined(separator: "\t")
}

func unpack(_ line: String) -> [String] {
    line.components(separatedBy: "\t").map { $0.replacingOccurrences(of: "%09", with: "\t")
        .replacingOccurrences(of: "%0A", with: "\n").replacingOccurrences(of: "%0D", with: "\r")
        .replacingOccurrences(of: "%25", with: "%") }
}

func activateUI() {
    let app = NSApplication.shared
    app.setActivationPolicy(.accessory)
    if app.mainMenu == nil {
        let bar = NSMenu(), entry = NSMenuItem(), edit = NSMenu(title: "编辑")
        for (label, key, action) in [("撤销","z","undo:"),("剪切","x","cut:"),("拷贝","c","copy:"),("粘贴","v","paste:"),("全选","a","selectAll:")] {
            edit.addItem(withTitle: label, action: Selector(action), keyEquivalent: key)
        }
        entry.submenu = edit; bar.addItem(entry); app.mainMenu = bar
        app.finishLaunching()
    }
    app.activate(ignoringOtherApps: true)
}

enum Field {
    case text(String, String)
    case font(String, String)
    case number(String, String, ClosedRange<Double>)
    case menu(String, [String], Int)
    case toggle(String, Bool)
    case secure(String, String)
    case color(String, String)
    case editor(String, String)
    case preview(String, String)
}

final class ToolDialog: NSObject, NSWindowDelegate {
    let window: NSPanel
    init(_ title:String, content:NSView, buttons:[String] = ["确定","取消"]) {
        activateUI()
        let stack=NSStackView(); stack.orientation = .vertical; stack.alignment = .leading; stack.spacing=16
        stack.addArrangedSubview(content)
        window=NSPanel(contentRect:.zero,styleMask:[.titled,.closable],backing:.buffered,defer:false)
        super.init()
        window.title=title; window.delegate=self; window.isReleasedWhenClosed=false
        window.hidesOnDeactivate=false; window.backgroundColor = .windowBackgroundColor
        if !buttons.isEmpty {
            let actions=NSStackView(); actions.spacing=8
            actions.addArrangedSubview(NSView())
            for (index,title) in buttons.enumerated() {
                let button=NSButton(title:title,target:self,action:#selector(choose(_:)))
                button.tag=index; button.bezelStyle = .rounded; button.font = .systemFont(ofSize:13)
                button.widthAnchor.constraint(greaterThanOrEqualToConstant:76).isActive=true
                if index==0 { button.keyEquivalent="\r" }
                if title=="取消" || title=="关闭" {button.keyEquivalent="\u{1b}"}
                actions.addArrangedSubview(button)
            }
            stack.addArrangedSubview(actions)
            actions.widthAnchor.constraint(equalTo:content.widthAnchor).isActive=true
        }
        let size=stack.fittingSize
        let root=NSView(frame:NSRect(x:0,y:0,width:size.width+32,height:size.height+32))
        stack.translatesAutoresizingMaskIntoConstraints=false; root.addSubview(stack)
        NSLayoutConstraint.activate([stack.leadingAnchor.constraint(equalTo:root.leadingAnchor,constant:16),stack.trailingAnchor.constraint(equalTo:root.trailingAnchor,constant:-16),stack.topAnchor.constraint(equalTo:root.topAnchor,constant:16),stack.bottomAnchor.constraint(equalTo:root.bottomAnchor,constant:-16)])
        window.contentView=root; window.setContentSize(root.frame.size)
    }
    @objc private func choose(_ sender:NSButton) { finish(sender.tag) }
    func finish(_ result:Int) { NSApplication.shared.stopModal(withCode:.init(rawValue:result)) }
    func windowShouldClose(_ sender:NSWindow)->Bool { finish(-1); return false }
    func run()->Int {
        window.center()
        let result=NSApplication.shared.runModal(for:window).rawValue
        window.orderOut(nil)
        return result
    }
}

final class NumberInput: NSStackView, NSTextFieldDelegate {
    let text=NSTextField(), stepper=NSStepper()
    var changed:(()->Void)?
    init(_ value:String,range:ClosedRange<Double>) {
        super.init(frame:.zero)
        orientation = .horizontal; spacing=3
        text.stringValue=value; text.font = .systemFont(ofSize:13); text.delegate=self
        stepper.minValue=range.lowerBound; stepper.maxValue=range.upperBound
        stepper.doubleValue=Double(value) ?? range.lowerBound; stepper.increment=1
        stepper.target=self; stepper.action = #selector(step(_:))
        addArrangedSubview(text); addArrangedSubview(stepper)
    }
    required init?(coder:NSCoder) {fatalError("init(coder:) has not been implemented")}
    func controlTextDidChange(_ notification:Notification) {
        if let value=Double(text.stringValue),value.isFinite {stepper.doubleValue=value}
        changed?()
    }
    @objc private func step(_ sender:NSStepper) {text.stringValue=String(format:"%g",sender.doubleValue); changed?()}
}

final class Form: NSObject, NSTextFieldDelegate {
    var onChange: (([String]) -> Void)?
    @objc func updatePreview() { onChange?(readers.map { $0() }) }
    func controlTextDidChange(_ notification: Notification) { updatePreview() }
    private var dialog:ToolDialog!
    private let fields: [Field]
    private var readers: [() -> String] = []

    init(_ title: String, _ fields: [Field], detail: String = "", extra: NSView? = nil, sidePreview: Bool = false, ok: String = "确定") {
        activateUI()
        self.fields = fields
        super.init()
        let stack = NSStackView()
        stack.orientation = .vertical; stack.alignment = .leading; stack.spacing = 8
        let hasEditor=fields.contains {if case .editor = $0 {return true}; if case .preview = $0 {return true}; return false}
        let width:CGFloat=hasEditor ? 540:396
        if !detail.isEmpty {
            let help=NSTextField(wrappingLabelWithString:detail); help.font = .systemFont(ofSize:12); help.textColor = .secondaryLabelColor
            help.widthAnchor.constraint(equalToConstant:width).isActive=true; stack.addArrangedSubview(help)
        }
        var first: NSView?
        var trailingRows:[NSView]=[]
        for field in fields {
            let row = NSStackView(); row.orientation = .horizontal; row.alignment = .centerY; row.spacing = 10
            let label: String, input: NSView
            switch field {
            case let .text(name, initial), let .secure(name, initial):
                label = name
                let box: NSTextField
                if case .secure = field { box = NSSecureTextField() } else { box = NSTextField() }
                box.stringValue = initial; box.delegate = self; box.font = .systemFont(ofSize:13); input = box; readers.append { box.stringValue }
            case let .font(name,initial):
                label=name
                let box=NSComboBox(); box.addItems(withObjectValues:NSFontManager.shared.availableFontFamilies.sorted())
                box.stringValue=initial; box.completes=true; box.font = .systemFont(ofSize:13); input=box
                readers.append{box.stringValue}
            case let .number(name,initial,range):
                label=name
                let box=NumberInput(initial,range:range)
                box.changed = {[weak self] in self?.updatePreview()}; input=box; readers.append{box.text.stringValue}
            case let .menu(name, options, index):
                label = name
                let box = NSPopUpButton(frame: .zero, pullsDown: false)
                box.addItems(withTitles: options); box.selectItem(at: min(max(index,0),max(0,options.count-1)))
                box.target = self; box.action = #selector(updatePreview)
                input = box; readers.append { String(box.indexOfSelectedItem) }
            case let .toggle(name, checked):
                label = ""
                let box = NSButton(checkboxWithTitle: name, target: nil, action: nil)
                box.target = self; box.action = #selector(updatePreview)
                box.state = checked ? .on : .off; input = box; readers.append { box.state == .on ? "1" : "0" }
            case let .color(name, initial):
                label = name
                let hex = Int(initial.trimmingCharacters(in:CharacterSet(charactersIn:"# ")),radix:16) ?? 0xffffff
                let well = NSColorWell()
                well.color = NSColor(srgbRed:CGFloat(hex >> 16)/255,green:CGFloat((hex >> 8) & 255)/255,blue:CGFloat(hex & 255)/255,alpha:1)
                well.target=self; well.action = #selector(updatePreview)
                input = well
                readers.append {
                    let c = well.color.usingColorSpace(.sRGB) ?? .white
                    return String(format:"%02X%02X%02X", Int((c.redComponent*255).rounded()), Int((c.greenComponent*255).rounded()), Int((c.blueComponent*255).rounded()))
                }
            case let .editor(name, initial), let .preview(name, initial):
                label = name
                let box = NSTextView(), scroll = NSScrollView()
                box.isRichText = false; box.allowsUndo = true; box.isAutomaticQuoteSubstitutionEnabled = false
                box.isAutomaticDashSubstitutionEnabled = false; box.font = .monospacedSystemFont(ofSize: 13, weight: .regular)
                if case .preview = field { box.isEditable = false }
                box.string = initial; box.isVerticallyResizable = true; box.autoresizingMask = [.width]
                box.textContainer?.widthTracksTextView = true
                scroll.borderType = .bezelBorder; scroll.hasVerticalScroller = true; scroll.documentView = box
                scroll.heightAnchor.constraint(equalToConstant: 240).isActive = true
                input = scroll; readers.append { box.string }; if first == nil { first = box }
            }
            let editor:Bool
            switch field {case .editor,.preview:editor=true;default:editor=false}
            if editor {row.orientation = .vertical; row.alignment = .leading; row.spacing=6}
            if !label.isEmpty {
                let text = NSTextField(labelWithString: label)
                text.font = .systemFont(ofSize:13)
                if !editor {text.widthAnchor.constraint(equalToConstant:108).isActive = true}
                row.addArrangedSubview(text)
            } else if extra == nil || sidePreview {
                let blank=NSView(); blank.widthAnchor.constraint(equalToConstant:108).isActive=true; row.addArrangedSubview(blank)
            }
            input.widthAnchor.constraint(equalToConstant:editor || (label.isEmpty && extra != nil && !sidePreview) ? width:width-118).isActive=true
            if let control=input as? NSControl {control.font = .systemFont(ofSize:13)}
            row.addArrangedSubview(input)
            if case .toggle = field,extra != nil,!sidePreview {trailingRows.append(row)} else {stack.addArrangedSubview(row)}
            if first == nil { first = (input as? NumberInput)?.text ?? input }
        }
        let contents: NSStackView
        if let extra = extra, sidePreview {
            let preview=NSBox(); preview.title="实时预览"
            let container=NSView(); extra.translatesAutoresizingMaskIntoConstraints=false; container.addSubview(extra)
            NSLayoutConstraint.activate([extra.leadingAnchor.constraint(equalTo:container.leadingAnchor),extra.trailingAnchor.constraint(equalTo:container.trailingAnchor),extra.topAnchor.constraint(equalTo:container.topAnchor),extra.bottomAnchor.constraint(equalTo:container.bottomAnchor)])
            preview.contentView=container
            preview.widthAnchor.constraint(equalTo:container.widthAnchor,constant:20).isActive=true
            preview.heightAnchor.constraint(equalTo:container.heightAnchor,constant:32).isActive=true
            contents = NSStackView(views:[stack,preview]); contents.alignment = .top; contents.spacing = 16
        } else {
            if let extra = extra { stack.addArrangedSubview(extra) }
            for row in trailingRows {stack.addArrangedSubview(row)}
            contents = stack
        }
        contents.frame = NSRect(origin: .zero, size: contents.fittingSize)
        dialog=ToolDialog(title,content:contents,buttons:[ok,"取消"])
        dialog.window.initialFirstResponder = first
    }

    func run() -> [String]? {
        while dialog.run() == 0 {
            let values = readers.map { $0() }
            if let i = fields.indices.first(where: { i in
                guard case let .number(_, _, range) = fields[i] else { return false }
                guard let n = Double(values[i]), n.isFinite else { return true }
                return !range.contains(n)
            }), case let .number(label, _, range) = fields[i] {
                let message = NSAlert(); message.messageText = label + "需要有效数值"
                message.informativeText = "\(range.lowerBound) ～ \(range.upperBound)"; message.runModal(); continue
            }
            return values
        }
        return nil
    }
}

func chooseFiles(_ title: String, extensions: [String], many: Bool = false) -> [URL] {
    activateUI(); let panel = NSOpenPanel()
    panel.title = title; panel.allowsMultipleSelection = many; panel.canChooseDirectories = false
    panel.allowedContentTypes = extensions.compactMap { UTType(filenameExtension: $0) }
    return panel.runModal() == .OK ? panel.urls : []
}

func chooseFolder(_ title: String) -> URL? {
    activateUI(); let panel = NSOpenPanel(); panel.title = title
    panel.canChooseDirectories = true; panel.canChooseFiles = false; panel.canCreateDirectories = true
    return panel.runModal() == .OK ? panel.url : nil
}

func saveFile(_ title: String, _ name: String) -> URL? {
    activateUI(); let panel = NSSavePanel(); panel.title = title; panel.nameFieldStringValue = name
    panel.canCreateDirectories = true
    return panel.runModal() == .OK ? panel.url : nil
}

@discardableResult
func runTool(_ executable: URL, _ args: [String], in cwd: URL? = nil, input: Data? = nil) throws -> Data {
    let process = Process()
    process.executableURL = executable; process.arguments = args; process.currentDirectoryURL = cwd
    let output = Pipe()
    process.standardOutput = output
    let temp = fm.temporaryDirectory.appendingPathComponent("slidesci-process-" + UUID().uuidString)
    try fm.createDirectory(at: temp, withIntermediateDirectories: false)
    defer { try? fm.removeItem(at: temp) }
    let errFile = temp.appendingPathComponent("error")
    try Data().write(to: errFile)
    let errorHandle = try FileHandle(forWritingTo: errFile); defer { try? errorHandle.close() }
    process.standardError = errorHandle
    var stdin: FileHandle?
    if let input = input {
        let infile = temp.appendingPathComponent("input")
        try input.write(to: infile); stdin = try FileHandle(forReadingFrom: infile); process.standardInput = stdin
    }
    defer { try? stdin?.close() }
    try process.run()
    let data = output.fileHandleForReading.readDataToEndOfFile()
    process.waitUntilExit()
    guard process.terminationStatus == 0 else {
        let detail = (try? String(contentsOf: errFile, encoding: .utf8)) ?? ""
        throw Problem(detail.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty ? executable.lastPathComponent + " 未完成操作。" : String(detail.prefix(900)))
    }
    return data
}

func options(_ operation: String, _ args: [String]) throws -> String {
    switch operation {
    case "Titles":
        guard args.count == 6 else { throw Problem("标题设置不完整。") }
        let f = Form("图片标题设置", [.font("字体",args[1]),.number("字号",args[2],1...400),.number("图距 (pt)",args[3],-500...500),.text("标题占位",args[0]),.toggle("自动编组图片与标题",args[5]=="1"),.toggle("标题居中",args[4]=="1")])
        guard let values=f.run() else {return ""}
        return pack([values[3],values[0],values[1],values[2],values[5],values[4]])
    case "Labels":
        guard args.count == 6 else { throw Problem("标签设置不完整。") }
        let templates = ["A","a","A)","a)","(A)","(a)","1","1)","Ⅰ","Ⅰ)","①)","①","一)","一"]
        let f = Form("图片标签设置", [.font("字体",args[1]),.number("字号",args[2],1...400),.menu("标签模板",templates,templates.firstIndex(of: args[0]) ?? 0),.number("X 偏移 (pt)",args[3],-1000...1000),.number("Y 偏移 (pt)",args[4],-1000...1000),.toggle("加粗",args[5]=="1")])
        guard let values = f.run() else { return "" }
        return pack([templates[Int(values[2])!],values[0],values[1],values[3],values[4],values[5]])
    case "spacing":
        return SpacingDialog(count:args.first ?? "").run()
    case "scale":
        return ScaleDialog(count:args.first ?? "").run()
    default: throw Problem("未知设置。")
    }
}
