import { Buffer } from 'node:buffer'
import { isRefusal } from '@office/core'
import { openSnapshot, readOffice, writeOffice } from '@office/doc'
import { OfficePackage, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { oldReport, dot } from './old-report.ts'

const tracked = [
  'This file has tracked changes. Pages show it as if all were accepted',
  'Track Changes is on in this file, but changes made here are saved without marks',
]
const opened = (bytes: Uint8Array) => {
  const read = readOffice(bytes, 'Report.doc')
  if (isRefusal(read)) return { parts: undefined, notes: [read.message] }
  const doc = openSnapshot(read.snapshot),
    left = writeOffice(doc, { copy: 'full', format: 'office', place: undefined })
  if (isRefusal(left)) return { parts: undefined, notes: [left.message] }
  const pack = OfficePackage.open(left.bytes)
  return { parts: pack, notes: read.notes }
}
const words = (pack: OfficePackage | undefined, path: string): string =>
  textOfBytes(pack?.bytes(path) ?? new Uint8Array())
const plain = (xml: string): string =>
  [...xml.matchAll(/<w:p[ >/]|<w:(?:t|delText|instrText)(?: [^>]*)?>([^<]*)/g)].map(([, text]) => text ?? '|').join('')

it('F01 F04 opens a Word 97 document with its text, headings, lists, tables, fields and sections [cap:DO-68]', () => {
  const { parts, notes } = opened(oldReport()),
    main = words(parts, 'word/document.xml')
  expect(notes).toEqual(tracked)
  expect(plain(main)).toBe(
    '|Results|Revenue grew 12% in 東京|Open the books|Close the books|Region|Revenue||2025|2026|See  REF Results \\h Results|Growth was 10%12%||Words in a box|Last of the first section|Closing words',
  )
  expect(main.match(/<w:pStyle w:val="[^"]+"\/>/g)).toEqual(['<w:pStyle w:val="heading1"/>'])
  expect(main).toMatch(/<w:rPr><w:b\/><w:color w:val="C01020"\/><w:sz w:val="28"\/><\/w:rPr><w:t>12%<\/w:t>/)
  expect(main).toMatch(/<w:spacing w:after="240"\/><w:jc w:val="center"\/>/)
  expect(main.match(/<w:numId w:val="1"\/>/g)).toHaveLength(2)
  expect(main).toMatch(/<w:numId w:val="0"\/>.*Last of the first section/s)
  expect(main).toMatch(/<w:rStyle w:val="Quiet"\/><w:i w:val="0"\/><\/w:rPr><w:t>Closing words/)
  expect(main).toContain('<w:tblHeader/>')
  expect(main).toMatch(/<w:gridSpan w:val="2"\/>/)
  expect(main.match(/<w:vMerge[^>]*>/g)).toEqual(['<w:vMerge w:val="restart"/>', '<w:vMerge/>'])
  expect(main.match(/w:fldCharType="\w+"/g)).toEqual([
    'w:fldCharType="begin"',
    'w:fldCharType="separate"',
    'w:fldCharType="end"',
  ])
  expect(main).toMatch(/<w:pgSz w:w="11906" w:h="16838"\/>.*<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"\/>/s)
  expect(main).toMatch(/<w:cols w:num="2" w:space="720"\/>/)
  expect(words(parts, 'word/numbering.xml')).toMatch(
    /<w:start w:val="4"\/><w:numFmt w:val="upperRoman"\/>.*<w:lvlText w:val="Step %1:"\/>/s,
  )
  expect(words(parts, 'word/styles.xml')).toMatch(/<w:name w:val="heading 1"\/>.*<w:keepNext\/>.*<w:sz w:val="32"\/>/s)
})
it('F01 F04 keeps the header, note, comment, tracked words, bookmark, picture and text box of a Word 97 document [cap:DO-68]', () => {
  const { parts } = opened(oldReport()),
    main = words(parts, 'word/document.xml')
  expect(plain(words(parts, 'word/header1.xml'))).toBe('|Group report|Words above the page')
  expect(main).toMatch(/<w:headerReference w:type="default" r:id="[^"]+"\/>/)
  expect(plain(words(parts, 'word/footnotes.xml'))).toContain('| Before tax')
  expect(main).toMatch(/<w:footnoteReference w:id="2"\/>/)
  expect(words(parts, 'word/comments.xml')).toMatch(/w:author="Ana"[^>]*w:initials="AB".*Check this number/s)
  expect(main).toMatch(/<w:commentRangeStart w:id="0"\/>.*12%.*<w:commentRangeEnd w:id="0"\/>/s)
  expect(main).toMatch(
    /<w:del [^>]*w:author="Reviewer One" w:date="2026-11-05T09:30:00Z"[^>]*>.*<w:delText>10%<\/w:delText>.*<w:ins [^>]*w:author="Reviewer One"[^>]*>.*<w:t>12%<\/w:t>/s,
  )
  expect(main).toMatch(/<w:bookmarkStart [^>]*w:name="Results"[^>]*\/>.*Results.*<w:bookmarkEnd /s)
  expect(main).toMatch(/<wp:extent cx="914400" cy="228600"\/>.*descr="A red dot"/s)
  const pictures = parts?.paths.filter((path) => path.startsWith('word/media/')) ?? []
  expect(pictures.map((path) => Buffer.from(parts?.bytes(path) ?? []).equals(dot))).toEqual([true])
  expect(main).toMatch(/<wps:txbx><w:txbxContent>.*Words in a box.*<\/w:txbxContent>/s)
  expect(words(parts, 'word/settings.xml')).toContain('<w:trackRevisions/>')
})
it('F01 opens a Word 97 document whose storage names are written in small letters [cap:DO-68]', () => {
  const file = oldReport(),
    small = (name: string): number =>
      file.write(name.toLowerCase(), file.lastIndexOf(Buffer.from(name, 'utf16le')), 'utf16le')
  expect([small('WordDocument'), small('1Table'), small('Data')]).toEqual([24, 12, 8])
  expect(opened(file).notes).toEqual(tracked)
})
it('F01 says which parts of a Word 97 document it left out [cap:DO-68]', () => {
  const empty = { bytes: Buffer.alloc(0) }
  expect(opened(oldReport({}, [{ name: 'Macros', ...empty }])).notes).toEqual([
    'Left out of the conversion: macros',
    ...tracked,
  ])
})
it('F01 P05 refuses locked, earlier, cut, looping, boasting, misnamed and huge Word files with a reason [cap:DO-68]', () => {
  const whole = oldReport(),
    cut = whole.subarray(0, 4096),
    looping = Buffer.from(whole),
    boasting = Buffer.from(whole),
    misnamed = Buffer.from(whole)
  looping.writeUInt32LE(looping.readUInt32LE(48), 512 + 4 * looping.readUInt32LE(48))
  boasting.writeUInt32LE(0x40000000, whole.indexOf(Buffer.from([0xec, 0xa5])) + 76)
  misnamed.writeUInt16LE(0xfffe, 512 * (whole.readUInt32LE(48) + 1) + 128 + 64)
  const refused = [
    oldReport({ flags: 0x0100 }),
    oldReport({ version: 0x65 }),
    cut,
    looping,
    boasting,
    misnamed,
    Buffer.concat([whole, Buffer.alloc(32 * 1024 * 1024)]),
    whole.subarray(0, 100),
  ].map((bytes) => opened(bytes).notes[0])
  expect(refused).toEqual([
    'This file is locked with a password. Save it without one first',
    'This file is from Word 95 or earlier. Open it in Word or LibreOffice and save it as DOCX',
    'This file is damaged. A part has the wrong size',
    'This file is damaged. A part of it is missing or used twice',
    'This Word 97–2003 file is damaged. A part of it lies outside the file',
    'This file is damaged. Its list of parts is broken',
    'This Word 97–2003 file is over 32 MB',
    'This file is damaged. It does not begin as an Office container',
  ])
})
it('F01 P05 answers for every changed byte pattern in the control tables of a Word 97 file [cap:DO-68]', () => {
  const whole = oldReport(),
    answers = new Set<string>()
  let seed = 20261223
  const next = (below: number): number => {
    seed = (Math.imul(seed, 1103515245) + 12345) >>> 0
    return (seed >>> 8) % below
  }
  for (let i = 0; i < 400; i++) {
    const changed = Buffer.from(whole)
    for (let j = 0; j <= i % 6; j++)
      changed.writeUInt8([0, 1, 127, 255, next(256)][next(5)] ?? 0, 512 + next(whole.length - 512))
    const read = readOffice(changed, 'Changed.doc')
    answers.add(isRefusal(read) ? read.refused : 'opened')
  }
  expect([...answers].sort()).toEqual(['invalid', 'opened'])
}, 60_000)
