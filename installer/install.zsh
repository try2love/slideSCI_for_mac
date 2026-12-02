#!/bin/zsh
set -eu
umask 077
resources=${0:A:h}
office="$HOME/Library/Group Containers/UBF8T346G9.Office"
content="$office/User Content.localized"
[[ -d "$content" ]] || content="$office/User Content"
[[ -d "$content" ]] || { print -u2 "请先启动 Microsoft PowerPoint 完成首次设置。"; exit 1; }
addins="$content/Add-Ins.localized"
[[ -d "$addins" ]] || addins="$content/Add-Ins"
private_dir="$addins/SlideSCI"
scripts_dir="$HOME/Library/Application Scripts/com.microsoft.Powerpoint"
installed="$private_dir/SlideSCI.ppam"
bridge="$scripts_dir/SlideSCIBridge.scpt"
kit="$scripts_dir/SlideSCIKit"
fail() { print -u2 -r -- "$1"; exit 1; }
manage() { /usr/bin/osascript "$resources/ManagePowerPoint.scpt" "$1" "$installed" "${2:-}"; }
[[ -f "$resources/SlideSCI.ppam" && -x "$resources/kit/SlideSCIHelper" && -x "$resources/kit/pandoc" && -f "$resources/SlideSCIBridge.scpt" ]] || fail "安装包不完整。"
[[ ! -L "$private_dir" && ! -L "$installed" && ! -L "$kit" && ! -L "$bridge" ]] || fail "SlideSCI 安装位置已被符号链接占用。"
[[ ! -e "$kit" || -f "$kit/SlideSCIKit.id" ]] || fail "同名工具目录已存在，请先核对它的来源。"
[[ ! -e "$bridge" || -f "$kit/SlideSCIKit.id" ]] || fail "同名桥接脚本已存在，请先核对它的来源。"
/bin/mkdir -p "$private_dir" "$scripts_dir"
zmodload zsh/system
: >> "$private_dir/.install.lock"
zsystem flock -t 12 -f lockfd "$private_dir/.install.lock" || fail "另一个 SlideSCI 安装程序正在运行。"
prior=$(manage state) || fail "无法读取 SlideSCI 的注册状态。请在 macOS 提示中允许安装器控制 PowerPoint。"
if [[ -f "$installed" && -f "$bridge" && -f "$kit/SlideSCIKit.id" && -f "$kit/OfficeWorkPath.txt" ]] && /usr/bin/cmp -s "$resources/kit/SlideSCIKit.id" "$kit/SlideSCIKit.id" && /usr/bin/cmp -s "$installed" "$resources/SlideSCI.ppam" && /usr/bin/cmp -s "$bridge" "$resources/SlideSCIBridge.scpt"; then
    manage enable >/dev/null || fail "PowerPoint 未启用 SlideSCI，请查看其窗口提示。"
    exit 0
fi
work=$(/usr/bin/mktemp -d "$private_dir/.install.XXXXXXXX")
stage=$(/usr/bin/mktemp -d "$scripts_dir/.slidesci.XXXXXXXX")
moved_ppam=0; moved_kit=0; moved_bridge=0; new_ppam=0; new_kit=0; new_bridge=0; touched=0; committed=0
finish() {
    local status_code="$1"
    set +e
    if (( ! committed && touched )); then
        manage unload >/dev/null 2>&1
        (( new_ppam )) && /bin/rm -f "$installed"
        (( new_kit )) && /bin/mv "$kit" "$stage/failed-kit"
        (( new_bridge )) && /bin/rm -f "$bridge"
        (( moved_ppam )) && /bin/mv "$work/previous.ppam" "$installed"
        (( moved_kit )) && /bin/mv "$stage/old-kit" "$kit"
        (( moved_bridge )) && /bin/mv "$stage/old.scpt" "$bridge"
        if [[ "$prior" == absent ]]; then manage remove >/dev/null 2>&1; else manage restore "$prior" >/dev/null 2>&1; fi
    fi
    if [[ -e "$work/previous.ppam" || -e "$stage/old-kit" || -e "$stage/old.scpt" ]] && (( ! committed )); then
        print -u2 -r -- "旧版备份位于 $work 和 $stage"
    else
        /bin/rm -rf "$work" "$stage"
    fi
    return "$status_code"
}
trap 'finish $?' EXIT
/bin/cp "$resources/SlideSCI.ppam" "$work/new.ppam"
/bin/cp "$resources/SlideSCIBridge.scpt" "$stage/new.scpt"
/usr/bin/ditto "$resources/kit" "$stage/new-kit"
print -r -- "$office/SlideSCI-Mac/Temporary" > "$stage/new-kit/OfficeWorkPath.txt"
if [[ "$prior" != absent ]]; then manage unload >/dev/null || fail "PowerPoint 未能停用旧版 SlideSCI。"; fi
touched=1
if [[ -f "$installed" ]]; then /bin/mv "$installed" "$work/previous.ppam"; moved_ppam=1; fi
if [[ -d "$kit" ]]; then /bin/mv "$kit" "$stage/old-kit"; moved_kit=1; fi
if [[ -f "$bridge" ]]; then /bin/mv "$bridge" "$stage/old.scpt"; moved_bridge=1; fi
/bin/mv "$stage/new-kit" "$kit"; new_kit=1
/bin/mv "$stage/new.scpt" "$bridge"; new_bridge=1
/bin/mv "$work/new.ppam" "$installed"; new_ppam=1
manage enable >/dev/null || fail "PowerPoint 未能启用 SlideSCI，正在恢复安装前的状态。"
[[ "$(manage state)" == "true/true" ]] || fail "PowerPoint 尚未确认加载并记住 SlideSCI。"
committed=1
