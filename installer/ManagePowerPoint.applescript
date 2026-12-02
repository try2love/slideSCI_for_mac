-- Register only this user's copy through PowerPoint's documented add-in collection.
on fileLocation(fileName)
	set fileName to fileName as text
	if fileName starts with "/" then return fileName
	try
		return POSIX path of (fileName as alias)
	on error
		return fileName
	end try
end fileLocation

on run argv
	set operation to item 1 of argv
	set installPath to item 2 of argv
	set ownedAddIn to missing value
	tell application id "com.microsoft.Powerpoint"
		with timeout of 180 seconds
			repeat with candidate in (get every add in)
				set candidateName to name of candidate as text
				if candidateName is "SlideSCI" or candidateName is "SlideSCI.ppam" then
					set originalLocation to full name of candidate as text
					if my fileLocation(originalLocation) is not installPath then error "PowerPoint 中已有其他位置的同名插件：" & originalLocation
					set ownedAddIn to contents of candidate
					exit repeat
				end if
			end repeat
			if operation is "state" then
				if ownedAddIn is missing value then return "absent"
				return (loaded of ownedAddIn as text) & "/" & (auto load of ownedAddIn as text)
			end if
			if operation is "enable" then
				if ownedAddIn is missing value then set ownedAddIn to register add in installPath
				set loaded of ownedAddIn to true
				if not (loaded of ownedAddIn) then error "PowerPoint 尚未加载 SlideSCI。"
				set auto load of ownedAddIn to true
				if not (auto load of ownedAddIn) then error "PowerPoint 尚未保存自动加载设置。"
				return "true/true"
			end if
			if operation is "unload" then
				if ownedAddIn is not missing value then set loaded of ownedAddIn to false
				return
			end if
			if operation is "remove" then
				if ownedAddIn is not missing value then
					set auto load of ownedAddIn to false
					set loaded of ownedAddIn to false
					set registered of ownedAddIn to false
				end if
				return
			end if
			if operation is "restore" then
				set priorState to item 3 of argv
				if ownedAddIn is missing value then set ownedAddIn to register add in installPath
				set loaded of ownedAddIn to (priorState starts with "true/")
				set auto load of ownedAddIn to (priorState ends with "/true")
				return
			end if
			error "无法识别的安装操作。"
		end timeout
	end tell
end run
