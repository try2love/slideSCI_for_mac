import AppKit

private final class SpacingCard: NSBox {
    let number:NumberInput, slider:NSSlider
    var changed=false
    init(_ title:String) {
        number=NumberInput("0.5",range:-100...100)
        slider=NSSlider(value:0.5,minValue:-5,maxValue:15,target:nil,action:nil)
        super.init(frame:NSRect(x:0,y:0,width:274,height:84))
        boxType = .custom;contentViewMargins = .zero;fillColor = .controlBackgroundColor;borderColor = .separatorColor;borderWidth=1;cornerRadius=0
        let content=NSView(frame:NSRect(x:0,y:0,width:274,height:84));contentView=content
        let label=NSTextField(labelWithString:title);label.font = .boldSystemFont(ofSize:12)
        label.textColor=NSColor(srgbRed:205/255,green:74/255,blue:38/255,alpha:1)
        label.frame=NSRect(x:10,y:50,width:160,height:20);content.addSubview(label)
        number.frame=NSRect(x:172,y:48,width:90,height:26);number.stepper.increment=0.1;content.addSubview(number)
        slider.frame=NSRect(x:10,y:10,width:252,height:25);slider.target=self;slider.action = #selector(slide)
        content.addSubview(slider)
        number.changed = {[weak self] in
            guard let self=self else{return};self.changed=true
            if let value=Double(self.number.text.stringValue) {self.slider.doubleValue=value}
        }
    }
    required init?(coder:NSCoder) {fatalError()}
    @objc private func slide() {
        number.text.stringValue=String(format:"%.2f",slider.doubleValue);number.stepper.doubleValue=slider.doubleValue;changed=true
    }
    var value:String {number.text.stringValue}
    var valid:Bool {Double(value).map{$0.isFinite && (-100...100).contains($0)} ?? false}
}

final class SpacingDialog: NSObject {
    private let horizontal=SpacingCard("水平间距 (厘米)"), vertical=SpacingCard("垂直间距 (厘米)")
    private var dialog:ToolDialog!
    init(count:String) {
        super.init()
        let content=NSView(frame:NSRect(x:0,y:0,width:274,height:324))
        content.widthAnchor.constraint(equalToConstant:274).isActive=true;content.heightAnchor.constraint(equalToConstant:324).isActive=true
        let info=NSTextField(labelWithString:"已选中 \(count) 个对象");info.font = .boldSystemFont(ofSize:12)
        info.frame=NSRect(x:0,y:300,width:274,height:22);content.addSubview(info)
        for (index,title) in ["水平均匀分布","垂直均匀分布"].enumerated() {
            let button=NSButton(title:title,target:self,action:#selector(distribute(_:)))
            button.tag=index+2;button.bezelStyle = .rounded;button.frame=NSRect(x:0,y:254-CGFloat(index)*38,width:274,height:32);content.addSubview(button)
        }
        horizontal.frame.origin=NSPoint(x:0,y:110);vertical.frame.origin=NSPoint(x:0,y:16)
        content.addSubview(horizontal);content.addSubview(vertical)
        dialog=ToolDialog("对齐间距设置",content:content)
    }
    @objc private func distribute(_ sender:NSButton) {dialog.finish(sender.tag)}
    func run()->String {
        while true {
            let result=dialog.run()
            if result==2 || result==3 {return pack([String(result),"0"])}
            guard result==0 else {return ""}
            guard horizontal.valid,vertical.valid else {
                let alert=NSAlert();alert.messageText="请输入 −100 至 100 厘米的有效间距。";alert.runModal();continue
            }
            var actions:[String]=[]
            if horizontal.changed {actions.append(pack(["0",horizontal.value]))}
            if vertical.changed {actions.append(pack(["1",vertical.value]))}
            return actions.joined(separator:"\n")
        }
    }
}

final class ScaleDialog: NSObject {
    private let number=NumberInput("100",range:10...500)
    private let slider=NSSlider(value:100,minValue:10,maxValue:300,target:nil,action:nil)
    private var dialog:ToolDialog!
    init(count:String) {
        super.init()
        let content=NSView(frame:NSRect(x:0,y:0,width:274,height:122))
        content.widthAnchor.constraint(equalToConstant:274).isActive=true;content.heightAnchor.constraint(equalToConstant:122).isActive=true
        let info=NSTextField(labelWithString:"已选中 \(count) 个对象");info.font = .boldSystemFont(ofSize:12)
        info.frame=NSRect(x:0,y:100,width:274,height:22);content.addSubview(info)
        let card=NSBox(frame:NSRect(x:0,y:0,width:274,height:84));card.boxType = .custom;card.contentViewMargins = .zero;card.fillColor = .controlBackgroundColor;card.borderColor = .separatorColor;card.borderWidth=1
        let box=NSView(frame:NSRect(x:0,y:0,width:274,height:84));card.contentView=box;content.addSubview(card)
        let label=NSTextField(labelWithString:"缩放比例");label.font = .boldSystemFont(ofSize:12)
        label.textColor=NSColor(srgbRed:205/255,green:74/255,blue:38/255,alpha:1);label.frame=NSRect(x:10,y:50,width:130,height:20);box.addSubview(label)
        number.frame=NSRect(x:152,y:48,width:90,height:26);box.addSubview(number)
        let percent=NSTextField(labelWithString:"%");percent.frame=NSRect(x:246,y:50,width:20,height:20);box.addSubview(percent)
        slider.frame=NSRect(x:10,y:10,width:252,height:25);slider.target=self;slider.action = #selector(slide);box.addSubview(slider)
        number.changed = {[weak self] in guard let self=self,let value=Double(self.number.text.stringValue) else{return};self.slider.doubleValue=value}
        dialog=ToolDialog("图文同缩比例设置",content:content)
    }
    @objc private func slide() {number.text.stringValue=String(Int(slider.doubleValue.rounded()));number.stepper.doubleValue=slider.doubleValue}
    func run()->String {
        while dialog.run()==0 {
            if let value=Double(number.text.stringValue),value.isFinite,(10...500).contains(value) {return number.text.stringValue}
            let alert=NSAlert();alert.messageText="请输入 10% 至 500% 的缩放比例。";alert.runModal()
        }
        return ""
    }
}
