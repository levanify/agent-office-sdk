import type { Program } from './programs.data.ts'
import { tryProtection } from './try-protection.ts'

const words = `
on joined(theList, joinMark)
  set AppleScript's text item delimiters to joinMark
  set joinedText to theList as text
  set AppleScript's text item delimiters to ""
  return joinedText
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
  set joinedText to last text item of thePath
  set AppleScript's text item delimiters to ""
  return joinedText
end nameOf
on halves(cellAddress)
  set AppleScript's text item delimiters to "!"
  set allParts to text items of cellAddress
  set AppleScript's text item delimiters to ""
  return {item 1 of allParts, item 2 of allParts}
end halves
`

export const windowList = `
ObjC.import('CoreGraphics')
ObjC.import('Foundation')
function run(argv) {
  const all = ObjC.deepUnwrap(ObjC.castRefToObject($.CGWindowListCopyWindowInfo(1, 0)))
  return JSON.stringify(all.filter((w) => w.kCGWindowOwnerName === argv[0] && w.kCGWindowLayer < 25).map((w) => ({ id: w.kCGWindowNumber, title: w.kCGWindowName ?? '', layer: w.kCGWindowLayer, width: w.kCGWindowBounds.Width, height: w.kCGWindowBounds.Height })))
}`

const names = (program: string, kind: string): string => `${words}
on run argv
  set allFacts to {}
  with timeout of 20 seconds
    tell application id "${program}"
      repeat with eachN from 1 to count of ${kind}s
        set end of allFacts to (name of ${kind} eachN) as text
      end repeat
    end tell
  end timeout
  return my joined(allFacts, linefeed)
end run`
export const openNames: Readonly<Record<Program, string>> = {
  Excel: names('com.microsoft.Excel', 'workbook'),
  PowerPoint: names('com.microsoft.Powerpoint', 'presentation'),
  Word: names('com.microsoft.Word', 'document'),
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
  set {sourcePath, copyPath, paperPath, fileKey} to items 1 thru 4 of argv
  set allFacts to {}
  with timeout of 3600 seconds
    tell application id "com.microsoft.Excel"
      if fileKey is "" then
        open workbook workbook file name sourcePath update links do not update links add to mru false
      else
        open workbook workbook file name sourcePath update links do not update links add to mru false password fileKey
      end if
      set myBook to workbook (my nameOf(sourcePath))
      set end of allFacts to my said("program version", version)
      set end of allFacts to my said("opened as", name of myBook)
      refresh all myBook
      repeat with eachN from 1 to count of worksheets of myBook
        calculate worksheet eachN of myBook
      end repeat
      if (count of argv) > 4 then
        repeat with eachOne in items 5 thru -1 of argv
          set {sheetName, cellSpot} to my halves(eachOne as text)
          set end of allFacts to my said(eachOne & " shown", string value of range cellSpot of worksheet sheetName of myBook)
        end repeat
      end if
      save workbook as myBook filename copyPath file format Excel XML file format add to most recently used list false
      save workbook as workbook (my nameOf(copyPath)) filename paperPath file format PDF file format add to most recently used list false
      if (exists workbook (my nameOf(paperPath))) then
        close workbook (my nameOf(paperPath)) saving no
      else
        close workbook (my nameOf(copyPath)) saving no
      end if
    end tell
  end timeout
  return my joined(allFacts, character id 30)
end run`,
  PowerPoint: `${words}
on run argv
  set {sourcePath, copyPath, paperPath, fileKey} to items 1 thru 4 of argv
  set allFacts to {}
  with timeout of 3600 seconds
    tell application id "com.microsoft.Powerpoint"
      open (POSIX file sourcePath)
      set myDeck to presentation (my nameOf(sourcePath))
      set end of allFacts to my said("program version", Version)
      set end of allFacts to my said("opened as", name of myDeck)
      set end of allFacts to my said("slides", count of slides of myDeck)
      repeat with eachS from 1 to count of slides of myDeck
        repeat with eachN from 1 to count of shapes of slide eachS of myDeck
          set eachOne to shape eachN of slide eachS of myDeck
          set factPlace to "Slide " & eachS & "/" & (name of eachOne)
          set end of allFacts to my said(factPlace & " left", left position of eachOne)
          set end of allFacts to my said(factPlace & " top", top of eachOne)
          set end of allFacts to my said(factPlace & " width", width of eachOne)
          set end of allFacts to my said(factPlace & " height", height of eachOne)
          set end of allFacts to my said(factPlace & " rotation", rotation of eachOne)
          try
            if has text frame of eachOne then
              set shapeWords to text range of text frame of eachOne
              set end of allFacts to my said(factPlace & " text", content of shapeWords)
              set end of allFacts to my said(factPlace & " font", font name of font of shapeWords)
              set end of allFacts to my said(factPlace & " size", font size of font of shapeWords)
              repeat with eachK from 1 to count of lines of shapeWords
                set end of allFacts to my said(factPlace & " line " & eachK, content of line eachK of shapeWords)
              end repeat
            end if
          end try
        end repeat
        set factPlace to "Slide " & eachS
        set slideMove to slide show transition of slide eachS of myDeck
        set end of allFacts to my said(factPlace & " transition", entry effect of slideMove)
        if advance on time of slideMove then set end of allFacts to my said(factPlace & " goes on after", advance time of slideMove)
        set effectCount to count of effects of main sequence of timeline of slide eachS of myDeck
        set end of allFacts to my said(factPlace & " effects", effectCount)
        repeat with eachN from 1 to effectCount
          set factPlace to "Slide " & eachS & " effect " & eachN
          set end of allFacts to my said(factPlace & " shape", name of shape of effect eachN of main sequence of timeline of slide eachS of myDeck)
          set end of allFacts to my said(factPlace & " kind", animation effect type of effect eachN of main sequence of timeline of slide eachS of myDeck)
          set end of allFacts to my said(factPlace & " leaves", exit animation of effect eachN of main sequence of timeline of slide eachS of myDeck)
          set end of allFacts to my said(factPlace & " lasts", round (1000 * (duration of timing of effect eachN of main sequence of timeline of slide eachS of myDeck)))
        end repeat
      end repeat
      save myDeck in (POSIX file copyPath) as save as Open XML presentation
      save presentation (my nameOf(copyPath)) in (POSIX file paperPath) as save as PDF
      close presentation (my nameOf(copyPath)) saving no
    end tell
  end timeout
  return my joined(allFacts, character id 30)
end run`,
  Word: `${words}on numberAfter(factKey)
  set AppleScript's text item delimiters to " "
  set lastPart to last text item of factKey
  set AppleScript's text item delimiters to ""
  return lastPart as integer
end numberAfter
on run argv
  set {sourcePath, copyPath, paperPath, fileKey} to items 1 thru 4 of argv
  set allFacts to {}
  with timeout of 3600 seconds
    tell application id "com.microsoft.Word"
      if fileKey is "" then
        open file name sourcePath confirm conversions false add to recent files false
      else
        open file name sourcePath confirm conversions false add to recent files false password document fileKey
      end if
      set myText to document (my nameOf(sourcePath))
      set end of allFacts to my said("program version", application version)
      set end of allFacts to my said("opened as", name of myText)
      repaginate myText
      set end of allFacts to my said("pages", compute statistics myText statistic statistic pages)
      set end of allFacts to my said("revisions", count of revisions of myText)
      repeat with eachN from 1 to count of paragraphs of myText
        set someText to text object of paragraph eachN of myText
        set factPlace to "paragraph " & eachN
        set end of allFacts to my said(factPlace & " text", content of someText)
        set end of allFacts to my said(factPlace & " page", get range information someText information type active end page number)
        try
          set end of allFacts to my said(factPlace & " number", list string of list format of someText)
        end try
      end repeat
      repeat with eachN from 1 to count of fields of myText
        set end of allFacts to my said("field " & eachN & " result", content of result range of field eachN of myText)
      end repeat
      save as myText file name copyPath file format format document default add to recent files false
      save as document (my nameOf(copyPath)) file name paperPath file format format PDF add to recent files false
      set openName to my nameOf(copyPath)
      if (exists document (my nameOf(paperPath))) then set openName to my nameOf(paperPath)
      if (count of argv) > 4 then
        repeat with eachOne in items 5 thru -1 of argv
          set fieldPlace to my numberAfter(eachOne as text)
          set newResult to "(unread)"
          try
            set content of result range of field fieldPlace of document openName to "?"
            update field (field fieldPlace of document openName)
            set newResult to content of result range of field fieldPlace of document openName
          end try
          set end of allFacts to my said(eachOne & " recalculated", newResult)
        end repeat
      end if
      close document openName saving no
    end tell
  end timeout
  return my joined(allFacts, character id 30)
end run`,
}
const inPlace = (program: string, kind: string, opening: string, work: string): string => `${words}
on run argv
  set {sourcePath, copyPath, paperPath, fileKey} to items 1 thru 4 of argv
  set allFacts to {}
  with timeout of 3600 seconds
    tell application id "${program}"
      ${opening}
      set myFile to ${kind} (my nameOf(sourcePath))
      set end of allFacts to my said("opened as", name of myFile)
      ${work}
      set saved of myFile to false
      save myFile
      close ${kind} (my nameOf(sourcePath)) saving no
    end tell
  end timeout
  return my joined(allFacts, character id 30)
end run`
const saveInPlace: Readonly<Partial<Record<Program, string>>> = {
  Excel: inPlace(
    'com.microsoft.Excel',
    'workbook',
    'open workbook workbook file name sourcePath update links do not update links add to mru false',
    `set end of allFacts to my said("program version", version)
      repeat with eachN from 1 to count of worksheets of myFile
        calculate worksheet eachN of myFile
      end repeat`,
  ),
  Word: inPlace(
    'com.microsoft.Word',
    'document',
    'open file name sourcePath confirm conversions false add to recent files false',
    'set end of allFacts to my said("program version", application version)',
  ),
}
export function scriptFor(program: Program, savesInPlace: boolean, triesProtection = false): string {
  if (triesProtection) {
    if (program !== 'Excel') throw new Error('There is no script that tries the protection of ' + program)
    return tryProtection(words)
  }
  const script = savesInPlace ? saveInPlace[program] : captureFile[program]
  if (script === undefined) throw new Error('There is no script that lets ' + program + ' save in place')
  return script
}
