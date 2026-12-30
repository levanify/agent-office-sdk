on run argv
    set sourceFile to POSIX file (item 1 of argv)
    set fileName to item 2 of argv
    set targetFile to (POSIX file (item 3 of argv)) as text
    with timeout of 90 seconds
        tell application "Microsoft PowerPoint"
            if exists presentation fileName then error "Capture file already open"
            open sourceFile
            try
                set myDoc to presentation fileName
                save myDoc in targetFile as save as PDF
            on error messageText number errorCode
                if exists presentation fileName then close presentation fileName saving no
                error messageText number errorCode
            end try
            close myDoc saving no
            return version & "|" & POSIX path of (path to application "Microsoft PowerPoint")
        end tell
    end timeout
end run
