import type { Program } from './programs.data.ts'

const words = `
on joined(theList, mark)
  set AppleScript's text item delimiters to mark
  set out to theList as text
  set AppleScript's text item delimiters to ""
  return out
end joined
on said(theKey, theValue)
  try
    return theKey & character id 31 & (theValue as text)
  on error
    return theKey & character id 31 & "(unread)"
  end try
end said
on nameOf(thePath)
  set AppleScript's text item delimiters to "/"
  set out to last text item of thePath
  set AppleScript's text item delimiters to ""
  return out
end nameOf
on halves(address)
  set AppleScript's text item delimiters to "!"
  set parts to text items of address
  set AppleScript's text item delimiters to ""
  return {item 1 of parts, item 2 of parts}
end halves
`

export const windowList = `
ObjC.import('CoreGraphics')
ObjC.import('Foundation')
function run(argv) {
  const all = ObjC.deepUnwrap(ObjC.castRefToObject($.CGWindowListCopyWindowInfo(1, 0)))
  return JSON.stringify(all.filter((w) => w.kCGWindowOwnerName === argv[0] && w.kCGWindowLayer < 25).map((w) => ({ id: w.kCGWindowNumber, title: w.kCGWindowName ?? '', width: w.kCGWindowBounds.Width, height: w.kCGWindowBounds.Height })))
}`

export const isRunning = `
on run argv
  return (application id (item 1 of argv) is running) as text
end run`

export const openNames: Readonly<Record<Program, string>> = {
  Excel: `${words}
on run argv
  with timeout of 20 seconds
    tell application id "com.microsoft.Excel"
      if (count of workbooks) is 0 then return ""
      set found to name of every workbook
    end tell
  end timeout
  return my joined(found, linefeed)
end run`,
  PowerPoint: `${words}
on run argv
  with timeout of 20 seconds
    tell application id "com.microsoft.Powerpoint"
      if (count of presentations) is 0 then return ""
      set found to name of every presentation
    end tell
  end timeout
  return my joined(found, linefeed)
end run`,
  Word: `${words}
on run argv
  with timeout of 20 seconds
    tell application id "com.microsoft.Word"
      if (count of documents) is 0 then return ""
      set found to name of every document
    end tell
  end timeout
  return my joined(found, linefeed)
end run`,
}

const closed = (program: string, kind: string): string => `
on run argv
  with timeout of 20 seconds
    tell application id "${program}"
      if (exists ${kind} (item 1 of argv)) then close ${kind} (item 1 of argv) saving no
    end tell
  end timeout
end run`
export const closeNamed: Readonly<Record<Program, string>> = {
  Excel: closed('com.microsoft.Excel', 'workbook'),
  PowerPoint: closed('com.microsoft.Powerpoint', 'presentation'),
  Word: closed('com.microsoft.Word', 'document'),
}

export const captureFile: Readonly<Record<Program, string>> = {
  Excel: `${words}
on run argv
  set {source, saved, printed} to items 1 thru 3 of argv
  set found to {}
  with timeout of 3600 seconds
    tell application id "com.microsoft.Excel"
      open workbook workbook file name source update links do not update links add to mru false
      set book to workbook (my nameOf(source))
      set end of found to my said("program version", version)
      set end of found to my said("opened as", name of book)
      repeat with n from 1 to count of worksheets of book
        calculate worksheet n of book
      end repeat
      if (count of argv) > 3 then
        repeat with one in items 4 thru -1 of argv
          set {sheetName, address} to my halves(one as text)
          set end of found to my said(one & " shown", string value of range address of worksheet sheetName of book)
        end repeat
      end if
      save workbook as book filename saved file format Excel XML file format add to most recently used list false
      save workbook as workbook (my nameOf(saved)) filename printed file format PDF file format add to most recently used list false
      if (exists workbook (my nameOf(printed))) then
        close workbook (my nameOf(printed)) saving no
      else
        close workbook (my nameOf(saved)) saving no
      end if
    end tell
  end timeout
  return my joined(found, character id 30)
end run`,
  PowerPoint: `${words}
on run argv
  set {source, saved, printed} to items 1 thru 3 of argv
  set found to {}
  with timeout of 3600 seconds
    tell application id "com.microsoft.Powerpoint"
      open (POSIX file source)
      set deck to presentation (my nameOf(source))
      set end of found to my said("program version", Version)
      set end of found to my said("opened as", name of deck)
      set end of found to my said("slides", count of slides of deck)
      repeat with s from 1 to count of slides of deck
        repeat with n from 1 to count of shapes of slide s of deck
          set one to shape n of slide s of deck
          set place to "Slide " & s & "/" & (name of one)
          set end of found to my said(place & " left", left position of one)
          set end of found to my said(place & " top", top of one)
          set end of found to my said(place & " width", width of one)
          set end of found to my said(place & " height", height of one)
          set end of found to my said(place & " rotation", rotation of one)
          try
            if has text frame of one then
              set words to text range of text frame of one
              set end of found to my said(place & " text", content of words)
              set end of found to my said(place & " font", font name of font of words)
              set end of found to my said(place & " size", font size of font of words)
              repeat with k from 1 to count of lines of words
                set end of found to my said(place & " line " & k, content of line k of words)
              end repeat
            end if
          end try
        end repeat
      end repeat
      save deck in (POSIX file saved) as save as Open XML presentation
      save presentation (my nameOf(saved)) in (POSIX file printed) as save as PDF
      close presentation (my nameOf(saved)) saving no
    end tell
  end timeout
  return my joined(found, character id 30)
end run`,
  Word: `${words}
on run argv
  set {source, saved, printed} to items 1 thru 3 of argv
  set found to {}
  with timeout of 3600 seconds
    tell application id "com.microsoft.Word"
      open file name source confirm conversions false add to recent files false
      set written to document (my nameOf(source))
      set end of found to my said("program version", application version)
      set end of found to my said("opened as", name of written)
      repaginate written
      set end of found to my said("pages", compute statistics written statistic statistic pages)
      set end of found to my said("revisions", count of revisions of written)
      repeat with n from 1 to count of paragraphs of written
        set spoken to text object of paragraph n of written
        set place to "paragraph " & n
        set end of found to my said(place & " text", content of spoken)
        set end of found to my said(place & " page", get range information spoken information type active end page number)
        try
          set end of found to my said(place & " number", list string of list format of spoken)
        end try
      end repeat
      repeat with n from 1 to count of fields of written
        set end of found to my said("field " & n & " result", content of result range of field n of written)
      end repeat
      save as written file name saved file format format document default add to recent files false
      save as document (my nameOf(saved)) file name printed file format format PDF add to recent files false
      if (exists document (my nameOf(printed))) then
        close document (my nameOf(printed)) saving no
      else
        close document (my nameOf(saved)) saving no
      end if
    end tell
  end timeout
  return my joined(found, character id 30)
end run`,
}
