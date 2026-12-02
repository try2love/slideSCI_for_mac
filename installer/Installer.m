#import <AppKit/AppKit.h>

static void finish(BOOL ok, NSString *detail) {
    NSAlert *alert = [NSAlert new];
    alert.messageText = ok ? @"SlideSCI 已安装" : @"SlideSCI 安装未完成";
    alert.informativeText = ok ? @"打开任意演示文稿，在顶部选择 SlideSCI 或 SlideSCI(2)。" : detail;
    [alert addButtonWithTitle:@"完成"];
    [alert runModal];
}
int main(void) {
    @autoreleasepool {
        NSApplication *app = NSApplication.sharedApplication;
        [app setActivationPolicy:NSApplicationActivationPolicyRegular];
        [app finishLaunching]; [app activateIgnoringOtherApps:YES];
        NSAlert *start = [NSAlert new];
        start.messageText = @"安装 SlideSCI for Mac";
        start.informativeText = @"为 Microsoft PowerPoint 添加科研组图和格式工具。安装后会随 PowerPoint 启动。";
        [start addButtonWithTitle:@"安装"]; [start addButtonWithTitle:@"取消"];
        if ([start runModal] != NSAlertFirstButtonReturn) return 0;
        NSTask *task = [NSTask new]; task.executableURL = [NSURL fileURLWithPath:@"/bin/zsh"];
        task.arguments = @[[NSBundle.mainBundle.resourcePath stringByAppendingPathComponent:@"install.zsh"]];
        NSPipe *output = NSPipe.pipe; task.standardError = output; task.standardOutput = output;
        NSError *error = nil;
        if (![task launchAndReturnError:&error]) { finish(NO, error.localizedDescription); return 1; }
        NSData *data = [output.fileHandleForReading readDataToEndOfFile];
        [task waitUntilExit]; [app activateIgnoringOtherApps:YES];
        NSString *detail = [[NSString alloc] initWithData:data encoding:NSUTF8StringEncoding];
        finish(task.terminationStatus == 0, detail.length ? detail : @"请查看 PowerPoint 的提示后重试。");
        return task.terminationStatus;
    }
}
