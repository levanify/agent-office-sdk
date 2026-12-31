import { Schema } from 'effect'
import { readFile } from 'node:fs/promises'
import { ArtifactId, isRefusal, type RawEdit, type Recorded, type Role } from '@office/core'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { textOfBytes, unpackFiles } from '@office/ooxml'
import { beforeAll, describe, expect, it } from 'vitest'
import { plainStyles, related, typed, type FileText } from '../file/made-file.ts'
import { leaveAsCsv, leaveAsOffice } from '../file/office-file.ts'
import { openSnapshot } from '../file/snapshot.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { changeFor, copyOf, snapshotFor } from '../read/for-role.ts'
import { linksIn } from '../read/links-in.ts'
import { readSheet } from '../read/read-workbook.ts'
import { searchEntries } from '../read/search-entries.ts'
import { pagesAt } from '../read/shown-pages.ts'
import { everyEdit } from './every-edit.data.ts'
import { atNine, calculated, contextOf, done, fromFile, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
})
const secret = 'SECRET',
  ranks: Readonly<Record<string, number>> = { viewer: 1, commenter: 2, editor: 3, owner: 4 }
const everyTextIn = (bytes: Uint8Array): string =>
  bytes[0] === 0x50 && bytes[1] === 0x4b
    ? [...unpackFiles(bytes)].map(([path, its]) => `${path}\n${everyTextIn(its)}`).join('\n')
    : textOfBytes(bytes)
const flat = (all: readonly Instruction[]): readonly Instruction[] =>
  all.flatMap((i) => ('inside' in i ? flat(i.inside) : [i]))
function drawn(book: WorkbookReader): string {
  const pages = pagesAt(book, undefined, fonts, 'Book')
  return isRefusal(pages)
    ? pages.message
    : Array.from({ length: pages.count }, (_, n) => pages.page(n))
        .flatMap((p) => [
          p?.title,
          ...flat(p?.instructions ?? []).map((i) => (i.kind === 'glyphs' ? i.text : i.kind === 'link' ? i.to : '')),
        ])
        .join('')
}
function reached(book: WorkbookReader, role: Role): Readonly<Record<string, string>> {
  const snapshot = snapshotFor(book, role),
    shown = openSnapshot(snapshot),
    clean = leaveAsOffice(book, 'clean', '2026-12-19T00:00:00Z')
  const asked = (['outline', 'content', 'object', 'comments', 'trace'] as const).flatMap((what) =>
    [undefined, ...book.sheets.flatMap((s) => [`'${s.name}'`, `'${s.name}'!A1:H12`])].map(
      (place) =>
        [
          `${what} ${place ?? ''}`,
          JSON.stringify(
            readSheet(book, { what, place, after: undefined, limit: what === 'object' ? 500 : 1_000, role }),
          ),
        ] as const,
    ),
  )
  return {
    ...Object.fromEntries(asked),
    snapshot: everyTextIn(snapshot),
    links: JSON.stringify(linksIn(shown)),
    copy: everyTextIn(copyOf(book, { role, from: Schema.decodeUnknownSync(ArtifactId)('a_copy') })),
    xlsx: isRefusal(clean) ? '' : everyTextIn(clean.bytes),
    pages: drawn(book),
    csv: book.sheets
      .map((s) => {
        const csv = leaveAsCsv(book, s.id)
        return isRefusal(csv) ? '' : textOfBytes(csv.bytes)
      })
      .join('\n'),
    search: JSON.stringify(searchEntries(book).filter((e) => (ranks[e.role] ?? 9) <= (ranks[role] ?? 0))),
  }
}
const leaks = (file: OpenSheet, role: Role = 'viewer'): readonly string[] =>
  Object.entries(reached(file.reader, role))
    .filter(([, text]) => text.includes(secret))
    .map(
      ([where, text]) => `${where} <${text.slice(Math.max(0, text.indexOf(secret) - 90), text.indexOf(secret) + 60)}>`,
    )
const does = (file: OpenSheet, ...edits: readonly RawEdit[]): Recorded => done(file.request(edits, contextOf(), atNine))
const numbers =
  '<row r="1"><c r="A1"><v>1</v></c><c r="B1" t="inlineStr"><is><t>Open</t></is></c></row><row r="2"><c r="A2"><v>2</v></c></row>'
const outside = (formula: string): FileText => ({
  sheets: [{ rows: `${numbers}<row r="3"><c r="A3"><f>${formula}</f><v>5</v></c></row>` }],
  workbook: {
    after:
      '<externalReferences><externalReference r:id="x1"/></externalReferences><definedNames><definedName name="Their">[1]SECRETsheet!$A$1</definedName></definedNames>',
    relations:
      '<Relationship Id="x1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>',
  },
  parts: {
    'xl/externalLinks/externalLink1.xml':
      '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="SECRETsheet"/></sheetNames></externalBook></externalLink>',
    'xl/externalLinks/_rels/externalLink1.xml.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="file:///C:/SECRET/SECRET.xlsx" TargetMode="External"/></Relationships>',
  },
  types:
    '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>',
})
const styled = plainStyles.replace(
    '<fonts',
    '<numFmts count="1"><numFmt numFmtId="170" formatCode="0&quot; SECRET&quot;"/></numFmts><fonts',
  ),
  quiet = '<definedNames><definedName name="Quiet" hidden="1">Sheet1!$A$1</definedName></definedNames>'
const anchor =
  '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
const shape = (about: string): FileText => ({
  sheets: [
    { rows: numbers, after: '<drawing r:id="d"/>', relations: related('d', 'drawing', '../drawings/drawing1.xml') },
  ],
  types: typed('xl/drawings/drawing1.xml', 'drawing'),
  parts: {
    'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor>${anchor}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" ${about}/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Box</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
  },
})
const plain: FileText = { sheets: [{ rows: numbers }] },
  named = (names: string): FileText => ({
    sheets: [{ rows: numbers }],
    workbook: { after: `<definedNames>${names}</definedNames>` },
  })
const opensAgain = 'open it again'

describe('what a viewer of a spreadsheet can reach', () => {
  it.each<readonly [string, FileText, readonly RawEdit[]]>([
    ['a note', plain, [{ edit: 'setNote', cell: 'A1', text: secret }]],
    ['a comment', plain, [{ edit: 'addComment', at: 'A1', text: secret }]],
    ['the path and the sheets of another workbook', outside('[1]SECRETsheet!A1'), []],
    ['another workbook behind a name', outside('Their*2'), []],
    [
      'a link to a file or a program',
      {
        sheets: [
          {
            rows: numbers,
            after: '<hyperlinks><hyperlink ref="A1" r:id="h1"/><hyperlink ref="A2" r:id="h2"/></hyperlinks>',
            relations: ['file:///C:/SECRET.xlsx', 'javascript:SECRET']
              .map(
                (to, i) =>
                  `<Relationship Id="h${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${to}" TargetMode="External"/>`,
              )
              .join(''),
          },
        ],
      },
      [],
    ],
    [
      'a text that was replaced',
      plain,
      [
        { edit: 'setCells', at: 'C1', values: [[secret]] },
        { edit: 'clearCells', range: 'C1' },
      ],
    ],
    [
      'a number format that no cell uses',
      { ...plain, styles: styled },
      [
        { edit: 'setStyle', range: 'A1', numberFormat: '0" SECRET"' },
        { edit: 'setStyle', range: 'A1', numberFormat: '0' },
      ],
    ],
    [
      'the source of a deleted row',
      plain,
      [
        { edit: 'citeSource', at: 'A2', web: 'https://example.com/SECRET', note: secret, quote: secret },
        { edit: 'deleteRows', rows: '2:2' },
      ],
    ],
    ['the note of a name', named('<definedName name="Rate" comment="SECRET">Sheet1!$A$1</definedName>'), []],
    ['a hidden name that nothing uses', named('<definedName name="SECRET" hidden="1">Sheet1!$A$1</definedName>'), []],
    ['a hidden shape', shape('name="SECRET" descr="SECRET" hidden="1"'), []],
    ['the path in the name of a shape', shape('name="C:\\SECRET\\logo.png" descr="C:\\SECRET\\logo.png"'), []],
  ])('P11 V11 keeps %s from a viewer, and from a commenter unless it is a comment', (what, text, edits) => {
    const file = fromFile(text)
    for (const edit of edits) does(file, edit)
    expect(leaks(file)).toEqual([])
    if (what !== 'a comment') expect(leaks(file, 'commenter')).toEqual([])
    else expect(leaks(file, 'commenter').filter((l) => !/^(comments|snapshot|search)/.test(l))).toEqual([])
  })
  it('P11 T01 reads the same cells, formulas and sources to a viewer as to an editor when nothing is hidden', () => {
    const { reader } = openSheet(calculated())
    for (const what of ['content', 'object', 'trace'] as const)
      for (const { name } of reader.sheets) {
        const asked = (role: Role): unknown => {
          const part = readSheet(reader, {
            what,
            place: `'${name}'!A1:H20`,
            after: undefined,
            limit: what === 'object' ? 500 : 1_000,
            role,
          })
          return isRefusal(part) ? part : { ...part, marks: [...part.marks.keys()] }
        }
        expect(JSON.stringify(asked('viewer'))).toBe(
          JSON.stringify(asked('editor'))
            .replaceAll('[1]Plan!', '[1]Other!')
            .replaceAll('not here: Budget.xlsx', 'not here'),
        )
      }
  })
  it('P11 tells nobody in a live change what a note or a comment says', () => {
    const start = openSheet(calculated())
    does(
      start,
      { edit: 'setNote', cell: 'Revenue!B4', text: secret },
      { edit: 'addComment', at: 'Revenue!B3', text: secret },
    )
    const bytes = start.save()
    for (const { edit, inputs } of everyEdit)
      for (const input of inputs) {
        const file = openSheet(bytes),
          result = file.request([{ edit, ...input }], contextOf(), atNine)
        if ('refusal' in result) continue
        const back = file.accept(result.undo, atNine, {}, 'undo')
        for (const change of 'refusal' in back ? [result] : [result, back])
          expect(JSON.stringify(changeFor(change, 'viewer', file.reader)), edit).not.toContain(secret)
      }
  })
  it('P11 P05 shows a viewer a number format that was unused when they opened the file and is used now', () => {
    const file = fromFile(plain),
      percent = { edit: 'setStyle', range: 'A1', numberFormat: '0.0%' }
    does(file, percent, { edit: 'setStyle', range: 'A1', numberFormat: '0' })
    const theirs = openSheet(snapshotFor(file.reader, 'viewer')),
      sent = changeFor(does(file, percent), 'viewer', file.reader),
      formatOf = ({ reader }: OpenSheet): unknown =>
        [...(reader.sheets[0]?.filledRows.values() ?? [])].flatMap((line) =>
          [...line.values()].map((c) => reader.style(c.style).numberFormat),
        )
    if (sent === opensAgain) throw new Error('A new look does not need a new copy')
    done(theirs.accept(sent.edits, atNine))
    expect(formatOf(theirs)).toEqual(formatOf(file))
    expect(formatOf(theirs)).toContain('0.0%')
  })
  it('P11 asks for a new copy when a change names something that a viewer does not have', () => {
    const file = fromFile({ ...plain, workbook: { after: quiet } })
    expect(changeFor(does(file, { edit: 'setCells', at: 'D1', values: [[4]] }), 'viewer', file.reader)).not.toBe(
      opensAgain,
    )
    expect(changeFor(does(file, { edit: 'setCells', at: 'D1', values: [['=Quiet*2']] }), 'viewer', file.reader)).toBe(
      opensAgain,
    )
    const linked = openSheet(calculated()),
      cut = does(linked, { edit: 'removeLink', at: 'l_1', oldIsFine: true }),
      back = linked.accept(cut.undo, atNine, {}, 'undo')
    if ('refusal' in back) throw new Error(back.refusal.message)
    expect(changeFor(back, 'viewer', linked.reader)).toBe(opensAgain)
  })
})
