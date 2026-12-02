on dispatch(payload)
    set parentPath to POSIX path of (path to library folder from user domain) & "Application Scripts/com.microsoft.Powerpoint/"
    set binaryPath to parentPath & "SlideSCIKit/SlideSCIHelper.app/Contents/MacOS/SlideSCIHelper"
    set requestPath to do shell script "/usr/bin/mktemp -t slidesci-request"
    try
        -- AppleScriptTask can invalidate Standard Additions file handles on Mac.
        -- Quote bounded chunks as data, preserving UTF-8 and literal shell syntax.
        set requestText to payload as text
        repeat with firstCharacter from 1 to (count characters of requestText) by 16384
            set lastCharacter to firstCharacter + 16383
            if lastCharacter > (count characters of requestText) then set lastCharacter to count characters of requestText
            set chunk to text firstCharacter thru lastCharacter of requestText
            do shell script "/usr/bin/printf %s " & quoted form of chunk & " >> " & quoted form of requestPath
        end repeat
        set reply to do shell script quoted form of binaryPath & " " & quoted form of requestPath without altering line endings
    on error detail
        set reply to "!" & detail
    end try
    do shell script "/bin/rm -f " & quoted form of requestPath
    return reply
end dispatch
