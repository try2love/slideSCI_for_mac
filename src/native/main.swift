import AppKit
import Foundation

private func workParent() throws -> URL {
    let path=try String(contentsOf:kit.appendingPathComponent("OfficeWorkPath.txt"),encoding:.utf8).trimmingCharacters(in:.newlines)
    guard path.hasPrefix("/") else { throw Problem("请重新安装 SlideSCI 以恢复 Office 临时目录。") }
    return URL(fileURLWithPath:path,isDirectory:true)
}

func dispatch(_ request:String) throws -> String {
    let fields=unpack(request.trimmingPrefixBOM), op=fields[0], a=Array(fields.dropFirst())
    switch op {
    case "scratch":
        let parent = try workParent()
        try fm.createDirectory(at:parent,withIntermediateDirectories:true,attributes:[.posixPermissions:0o700])
        let dir=parent.appendingPathComponent("SlideSCI-" + UUID().uuidString,isDirectory:true)
        try fm.createDirectory(at:dir,withIntermediateDirectories:false,attributes:[.posixPermissions:0o700])
        return dir.path
    case "clean":
        let path=URL(fileURLWithPath:a[0]),name=path.lastPathComponent
        guard path.deletingLastPathComponent().standardizedFileURL.path == (try workParent()).standardizedFileURL.path, name.hasPrefix("SlideSCI-"),UUID(uuidString:String(name.dropFirst("SlideSCI-".count))) != nil else {throw Problem("临时目录无效。")}
        try fm.removeItem(at:path); return ""
    case "Titles","Labels","scale","spacing": return try options(op,a)
    case "clipboardFiles","stageFiles","pickMedia","reveal","exportOriginal","copyOriginal","exportOptions","deliverPages": return try mediaCommand(op,a)
    case "content":return try contentCommand(a)
    case "mergeList":return try imagingCommand("merge",[a[0]]+a[1].components(separatedBy:"\n"))
    case "color","zoom","chooseZoom","scaleBar":return try imagingCommand(op,a)
    case "library","storeAsset":return try libraryCommand(op,a)
    case "readFov","readScale","writeMetadata": return try metadata(op,a)
    case "assistant":return try assistant(a[0])
    default:throw Problem("无法识别 SlideSCI 操作。")
    }
}

extension String { var trimmingPrefixBOM:String { hasPrefix("\u{feff}") ? String(dropFirst()) : self } }

do {
    guard CommandLine.arguments.count==2 else {throw Problem("请选择 PowerPoint 顶部的 SlideSCI 命令。")}
    let file=URL(fileURLWithPath:CommandLine.arguments[1])
    let result=try dispatch(String(contentsOf:file,encoding:.utf8))
    FileHandle.standardOutput.write(Data(result.utf8))
} catch {
    FileHandle.standardOutput.write(Data(("!"+error.localizedDescription).utf8))
    exit(1)
}
