import AppKit

private func assetRoot() throws -> URL {
    let base = try fm.url(for:.applicationSupportDirectory,in:.userDomainMask,appropriateFor:nil,create:true)
    let url = base.appendingPathComponent("SlideSCI/素材库",isDirectory:true)
    try fm.createDirectory(at:url,withIntermediateDirectories:true); return url
}

private func safeName(_ value:String) throws -> String {
    let name=value.trimmingCharacters(in:.whitespacesAndNewlines)
    guard !name.isEmpty, !name.hasPrefix("."), name.rangeOfCharacter(from:CharacterSet(charactersIn:"/\\:\0\n\r\t*?[]")) == nil else { throw Problem("请使用有效的文件或文件夹名称。") }
    return name
}

private final class AssetCanvas: NSView {
    override var isFlipped:Bool {true}
}

private final class AssetCard: NSButton {
    var thumbnail:NSImage?
    override var isFlipped:Bool {false}
    override func draw(_ dirtyRect:NSRect) {
        super.draw(dirtyRect)
        NSColor.controlBackgroundColor.setFill(); bounds.fill()
        NSColor.separatorColor.setStroke(); NSBezierPath(rect:bounds.insetBy(dx:0.5,dy:0.5)).stroke()
        let picture=NSRect(x:6,y:35,width:bounds.width-12,height:(bounds.width-12)*0.75)
        NSColor(white:0.96,alpha:1).setFill(); picture.fill()
        if let image=thumbnail {
            let ratio=min(picture.width/max(1,image.size.width),picture.height/max(1,image.size.height))
            let size=NSSize(width:image.size.width*ratio,height:image.size.height*ratio)
            image.draw(in:NSRect(x:picture.midX-size.width/2,y:picture.midY-size.height/2,width:size.width,height:size.height))
        }
        let style=NSMutableParagraphStyle(); style.alignment = .center; style.lineBreakMode = .byTruncatingMiddle
        (title as NSString).draw(in:NSRect(x:6,y:7,width:bounds.width-12,height:18),withAttributes:[.font:NSFont.systemFont(ofSize:12),.foregroundColor:NSColor.labelColor,.paragraphStyle:style])
        if isHighlighted {NSColor.selectedControlColor.withAlphaComponent(0.15).setFill();bounds.fill()}
    }
}

private final class AssetList: NSObject, NSSearchFieldDelegate {
    let root:URL, view=NSStackView(), search=NSSearchField(), canvas=AssetCanvas(), path=NSTextField(labelWithString:"")
    let scroll=NSScrollView(), back=NSButton(), save=NSButton(), export=NSButton()
    var folder:URL, entries:[URL]=[], all:[URL]=[], selected:URL?
    var perform:((Int)->Void)?
    init(_ root:URL,folder:URL,canSave:Bool) throws {
        self.root=root; self.folder=folder
        super.init()
        view.orientation = .vertical; view.alignment = .leading; view.spacing=10
        view.widthAnchor.constraint(equalToConstant:504).isActive=true
        search.placeholderString="搜索素材..."; search.delegate=self
        let refresh=icon("arrow.clockwise",title:"刷新",action:#selector(refreshItems))
        let open=icon("folder",title:"打开素材库文件夹",action:#selector(openFolder))
        let searchRow=NSStackView(views:[search,refresh,open]); searchRow.spacing=6
        searchRow.widthAnchor.constraint(equalToConstant:504).isActive=true; view.addArrangedSubview(searchRow)
        let actions=NSStackView(); actions.spacing=6
        for (index,title) in ["保存素材","新建文件夹","导入","导出"].enumerated() {
            let button=index==0 ? save:index==3 ? export:NSButton()
            button.title=title; button.tag=index+1; button.bezelStyle = .rounded; button.font = .systemFont(ofSize:13)
            button.target=self;button.action = #selector(action(_:)); actions.addArrangedSubview(button)
            button.widthAnchor.constraint(equalToConstant:index<2 ? 125:118).isActive=true
        }
        save.isEnabled=canSave; save.bezelColor = .controlAccentColor; view.addArrangedSubview(actions)
        back.title="返回"; back.image=NSImage(systemSymbolName:"chevron.left",accessibilityDescription:nil)
        back.imagePosition = .imageLeading; back.bezelStyle = .rounded;back.target=self;back.action = #selector(goBack)
        path.font = .systemFont(ofSize:12); path.lineBreakMode = .byTruncatingMiddle
        let location=NSStackView(views:[back,path]); location.spacing=8; view.addArrangedSubview(location)
        scroll.hasVerticalScroller=true;scroll.autohidesScrollers=true;scroll.drawsBackground=true
        scroll.backgroundColor=NSColor(white:0.95,alpha:1);scroll.documentView=canvas;scroll.borderType = .lineBorder
        scroll.widthAnchor.constraint(equalToConstant:504).isActive=true;scroll.heightAnchor.constraint(equalToConstant:360).isActive=true
        view.addArrangedSubview(scroll)
        try reload()
    }
    private func icon(_ name:String,title:String,action:Selector)->NSButton {
        let button=NSButton(image:NSImage(systemSymbolName:name,accessibilityDescription:title)!,target:self,action:action)
        button.bezelStyle = .rounded;button.toolTip=title;button.setAccessibilityLabel(title)
        button.widthAnchor.constraint(equalToConstant:30).isActive=true;return button
    }
    private func reload() throws {
        let enumerator=fm.enumerator(at:root,includingPropertiesForKeys:[.isRegularFileKey,.isSymbolicLinkKey],options:[.skipsHiddenFiles])
        all=(enumerator?.allObjects as? [URL] ?? []).filter {
            $0.pathExtension.lowercased()=="pptx" && (try? $0.resourceValues(forKeys:[.isRegularFileKey,.isSymbolicLinkKey])).map{$0.isRegularFile==true && $0.isSymbolicLink != true} == true
        }
        export.isEnabled = !all.isEmpty
        showFolder()
    }
    private func showFolder() {
        let query=search.stringValue.trimmingCharacters(in:.whitespacesAndNewlines)
        if query.isEmpty {
            entries=((try? fm.contentsOfDirectory(at:folder,includingPropertiesForKeys:[.isDirectoryKey,.isRegularFileKey,.isSymbolicLinkKey],options:[.skipsHiddenFiles])) ?? []).filter {
                guard let value=try? $0.resourceValues(forKeys:[.isDirectoryKey,.isRegularFileKey,.isSymbolicLinkKey]),value.isSymbolicLink != true else{return false}
                return value.isDirectory==true || (value.isRegularFile==true && $0.pathExtension.lowercased()=="pptx")
            }
        } else {entries=all.filter{$0.path.dropFirst(root.path.count+1).localizedCaseInsensitiveContains(query)}}
        entries.sort {a,b in
            let ad=(try? a.resourceValues(forKeys:[.isDirectoryKey]).isDirectory)==true
            let bd=(try? b.resourceValues(forKeys:[.isDirectoryKey]).isDirectory)==true
            return ad != bd ? ad:a.lastPathComponent.localizedStandardCompare(b.lastPathComponent) == .orderedAscending
        }
        canvas.subviews.forEach{$0.removeFromSuperview()}
        let rows=max(1,(entries.count+2)/3)
        canvas.frame=NSRect(x:0,y:0,width:488,height:max(360,CGFloat(rows)*164+12))
        for (index,url) in entries.enumerated() {
            let isFolder=(try? url.resourceValues(forKeys:[.isDirectoryKey]).isDirectory)==true
            let card=AssetCard(frame:NSRect(x:8+CGFloat(index%3)*160,y:8+CGFloat(index/3)*164,width:152,height:152))
            card.title=isFolder ? url.lastPathComponent:url.deletingPathExtension().lastPathComponent
            card.thumbnail=isFolder ? NSWorkspace.shared.icon(forFile:url.path):NSImage(contentsOf:url.deletingPathExtension().appendingPathExtension("png"))
            card.tag=index;card.target=self;card.action = #selector(openCard(_:));card.isBordered=false
            card.setAccessibilityLabel(card.title);card.toolTip=isFolder ? "打开文件夹："+card.title:"插入素材："+card.title
            canvas.addSubview(card)
        }
        if entries.isEmpty {
            let empty=NSTextField(labelWithString:query.isEmpty ? "暂无素材":"没有找到匹配的素材")
            empty.textColor = .secondaryLabelColor;empty.alignment = .center;empty.frame=NSRect(x:0,y:155,width:488,height:24);canvas.addSubview(empty)
        }
        let relative=String(folder.path.dropFirst(root.path.count)).trimmingCharacters(in:CharacterSet(charactersIn:"/"))
        path.stringValue=relative.isEmpty ? "素材库":"素材库 / "+relative.replacingOccurrences(of:"/",with:" / ")
        back.isEnabled=folder != root; scroll.contentView.scroll(to:.zero);scroll.reflectScrolledClipView(scroll.contentView)
    }
    @objc private func openCard(_ sender:NSButton) {
        let item=entries[sender.tag]
        if (try? item.resourceValues(forKeys:[.isDirectoryKey]).isDirectory)==true {folder=item;search.stringValue="";showFolder()}
        else {selected=item;perform?(0)}
    }
    @objc private func action(_ sender:NSButton) {perform?(sender.tag)}
    @objc private func refreshItems() {try? reload()}
    @objc private func openFolder() {NSWorkspace.shared.open(folder)}
    @objc private func goBack() {if folder != root {folder=folder.deletingLastPathComponent();search.stringValue="";showFolder()}}
    func controlTextDidChange(_ notification:Notification) {showFolder()}
}

func libraryCommand(_ op:String,_ args:[String]) throws -> String {
    let root=try assetRoot(), dir=URL(fileURLWithPath:args[0])
    if op=="storeAsset" {
        let rel=args[1].components(separatedBy:"/"), names=try rel.map(safeName)
        var folder=root
        for name in names.dropLast() { folder.appendPathComponent(name,isDirectory:true) }
        try fm.createDirectory(at:folder,withIntermediateDirectories:true)
        let target=unusedFile(folder,(names.last ?? "素材")+".pptx"), image=target.deletingPathExtension().appendingPathExtension("png")
        let preview=dir.appendingPathComponent("asset.png")
        if args.count==8 {
            let values=args.dropFirst(2).compactMap(Double.init)
            guard values.count==6,values[4]>0,values[5]>0 else {throw Problem("素材预览尺寸无效。")}
            let source=try readImage(preview),xScale=Double(source.width)/values[4],yScale=Double(source.height)/values[5]
            let bounds=CGRect(x:0,y:0,width:source.width,height:source.height)
            let region=CGRect(x:(values[0]-8)*xScale,y:(values[1]-8)*yScale,width:(values[2]+16)*xScale,height:(values[3]+16)*yScale).intersection(bounds).integral
            guard let cropped=source.cropping(to:region) else {throw Problem("素材不在幻灯片可见范围内。")}
            try png(cropped,to:image)
        } else {try fm.copyItem(at:preview,to:image)}
        do { try fm.copyItem(at:dir.appendingPathComponent("asset.pptx"),to:target) } catch { try? fm.removeItem(at:image); throw error }
        return ""
    }
    activateUI()
    var folder=root
    while true {
        let list=try AssetList(root,folder:folder,canSave:args.count>1 && args[1]=="1")
        let dialog=ToolDialog("素材库",content:list.view,buttons:[])
        list.perform = {[weak dialog] in dialog?.finish($0)}
        let result=dialog.run(); folder=list.folder
        switch result {
        case 0:
            guard let target=list.selected else { continue }
            let staged=dir.appendingPathComponent("asset.pptx");try fm.copyItem(at:target,to:staged)
            return pack(["insert",staged.path])
        case 1:
            let folders=(fm.enumerator(at:root,includingPropertiesForKeys:[.isDirectoryKey],options:[.skipsHiddenFiles])?.allObjects as? [URL] ?? []).filter{(try? $0.resourceValues(forKeys:[.isDirectoryKey]).isDirectory)==true}.sorted{$0.path<$1.path}
            let labels=["素材库"]+folders.map{String($0.path.dropFirst(root.path.count+1))}
            guard let v=Form("保存选中素材",[.text("素材名称",""),.menu("文件夹",labels,folders.firstIndex(of:folder).map{$0+1} ?? 0)]).run() else { continue }
            let name=try safeName(v[0]),index=Int(v[1]) ?? 0
            return pack(["save",index==0 ? name : labels[index]+"/"+name])
        case 2:
            if let v=Form("新建素材文件夹",[.text("名称","")]).run() { try fm.createDirectory(at:folder.appendingPathComponent(try safeName(v[0])),withIntermediateDirectories:false) }
        case 3:
            guard let archive=chooseFiles("导入素材库",extensions:["zip"]).first else { continue }
            try importAssetArchive(archive,to:root,in:dir)
        case 4:
            guard !list.all.isEmpty,let out=saveFile("导出素材库","SlideSCI-素材库.zip") else { continue }
            let tmp=dir.appendingPathComponent(UUID().uuidString+".zip")
            try exportAssetArchive(root,to:tmp)
            try Data(contentsOf:tmp).write(to:out,options:.atomic)
        default: return ""
        }
    }
}
func importAssetArchive(_ archive:URL,to root:URL,in work:URL) throws {
    let listing=try assetArchiveTool(["-tf",archive.path])
    guard let text=String(data:listing,encoding:.utf8) else { throw Problem("素材包文件名需要 UTF-8 编码。") }
    let imported=work.appendingPathComponent(UUID().uuidString); try fm.createDirectory(at:imported,withIntermediateDirectories:true)
    var count=0
    for line in text.split(separator:"\n").map(String.init) where !line.hasSuffix("/") {
        let ext=(line as NSString).pathExtension.lowercased()
        guard ["png","pptx"].contains(ext), !line.hasPrefix("/") else { continue }
        let parts=try line.components(separatedBy:"/").map(safeName)
        let target=parts.reduce(imported){$0.appendingPathComponent($1)}
        try fm.createDirectory(at:target.deletingLastPathComponent(),withIntermediateDirectories:true)
        try assetArchiveTool(["-xOf",archive.path,"--",line]).write(to:target,options:.withoutOverwriting)
        if ext=="pptx" { count += 1 }
    }
    guard count>0 else { throw Problem("素材包内没有 .pptx 素材。") }
    var name=try safeName(archive.deletingPathExtension().lastPathComponent)
    if fm.fileExists(atPath:root.appendingPathComponent(name).path) { name += "-" + String(UUID().uuidString.prefix(6)) }
    try fm.moveItem(at:imported,to:root.appendingPathComponent(name))
}

func exportAssetArchive(_ root:URL,to archive:URL) throws {
    let enumerator=fm.enumerator(at:root,includingPropertiesForKeys:[.isRegularFileKey,.isSymbolicLinkKey],options:[.skipsHiddenFiles])
    let files=(enumerator?.allObjects as? [URL] ?? []).filter {
        ["pptx","png"].contains($0.pathExtension.lowercased()) && (try? $0.resourceValues(forKeys:[.isRegularFileKey,.isSymbolicLinkKey])).map{$0.isRegularFile==true && $0.isSymbolicLink != true} == true
    }.map{String($0.path.dropFirst(root.path.count+1))}.sorted()
    let input=Data((files.joined(separator:"\0")+"\0").utf8)
    _ = try assetArchiveTool(["-cf",archive.path,"--format","zip","--options","zip:hdrcharset=UTF-8","--null","-T","-"],in:root,input:input)
}

private func assetArchiveTool(_ args:[String],in cwd:URL?=nil,input:Data?=nil) throws -> Data {
    // macOS unzip corrupts some UTF-8 names; bsdtar also needs a UTF-8 locale
    // when launched by Office, otherwise its listing uses octal escapes.
    try runTool(URL(fileURLWithPath:"/usr/bin/env"),["LC_ALL=en_US.UTF-8","/usr/bin/tar"]+args,in:cwd,input:input)
}
