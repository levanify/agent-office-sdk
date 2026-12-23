export const tryProtection = (words: string): string => `${words}
on run argv
  set {sourcePath, copyPath, paperPath, fileKey, lockedSpot, openSpot} to items 1 thru 6 of argv
  set allFacts to {}
  with timeout of 3600 seconds
    tell application id "com.microsoft.Excel"
      open workbook workbook file name sourcePath update links do not update links add to mru false
      set myBook to workbook (my nameOf(sourcePath))
      set end of allFacts to my said("program version", version)
      set end of allFacts to my said("opened as", name of myBook)
      save workbook as myBook filename copyPath file format Excel XML file format add to most recently used list false
      set myBook to workbook (my nameOf(copyPath))
      set mySheet to worksheet 1 of myBook
      set display alerts to false
      try
        set lockedCell to range lockedSpot of mySheet
        set openCell to range openSpot of mySheet
        try
          set value of lockedCell to "tried"
        end try
        set end of allFacts to my said("locked cell takes a value", ((value of lockedCell) as text) is "tried")
        try
          set value of openCell to "tried"
        end try
        set end of allFacts to my said("open cell takes a value", ((value of openCell) as text) is "tried")
        try
          set bold of font object of lockedCell to true
        end try
        set end of allFacts to my said("locked cell takes a format", bold of font object of lockedCell)
        set sheetCount to count of worksheets of myBook
        try
          make new worksheet at end of myBook
        end try
        set end of allFacts to my said("workbook takes a new sheet", (count of worksheets of myBook) > sheetCount)
        set mySheet to worksheet 1 of myBook
        if (count of argv) > 6 then
          try
            unprotect mySheet password ((item 7 of argv) & "?")
          end try
          set end of allFacts to my said("protected after a wrong password", protect contents of mySheet)
          try
            unprotect mySheet password (item 7 of argv)
          end try
          set end of allFacts to my said("protected after the password", protect contents of mySheet)
        end if
        set display alerts to true
      on error whatWrong
        set display alerts to true
        close workbook (my nameOf(copyPath)) saving no
        error whatWrong
      end try
      close workbook (my nameOf(copyPath)) saving no
    end tell
  end timeout
  return my joined(allFacts, character id 30)
end run`
