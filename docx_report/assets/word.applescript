on run argv
    set docPath to item 1 of argv
    set pdfTarget to item 2 of argv
    set includeContents to ((item 3 of argv) is "toc")
    set fileRef to POSIX file docPath as alias
    set hfsPath to fileRef as text
    with timeout of 90 seconds
        tell application "Microsoft Word"
            open fileRef file name docPath confirm conversions false add to recent files false
            delay 0.6
            repeat with ix from 1 to count of documents
                set dd to a reference to document ix
                if (full name of dd as text) is hfsPath then
                    try
                        repaginate dd
                        if includeContents then update page numbers (table of contents 1 of dd)
                        repaginate dd
                        save dd
                        save as dd file name pdfTarget file format format PDF add to recent files false
                        delay 0.4
                        if (full name of dd as text) is hfsPath then close dd saving no
                        return "OK"
                    on error errMsg number errCode
                        try
                            if (full name of dd as text) is hfsPath then close dd saving no
                        end try
                        error errMsg number errCode
                    end try
                end if
            end repeat
        end tell
    end timeout
    error "Word не открыл временный документ"
end run
