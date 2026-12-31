import { Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { Amount, UserText } from '@office/core'
import { bytesOfText, OfficePackage, textOfBytes } from '@office/ooxml'
import { holdsCells } from '../model/holds-cells.ts'
import { columnKey, rowKey } from '../model/ids.ts'
import { DrawingId } from '../model/sheet-parts.ts'
import {
  faultsIn,
  formulaAt,
  madeFile,
  opened,
  partIn,
  pathsIn,
  put,
  putFormula,
  related,
  sameFile,
  valueAt,
  written,
} from './made-file.ts'
import { readWorkbook } from './read-workbook.ts'

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  rows =
    '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row><row r="2"><c r="B2"><f>B1</f><v>2</v></c></row>'
const relation = (id: string, kind: string, target: string): string =>
    `<Relationship Id="${id}" Type="${office}/${kind}" Target="${target}"/>`,
  declared = (path: string, type: string): string => `<Override PartName="/${path}" ContentType="${type}"/>`

describe('parts that we keep', () => {
  const chain =
    '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B2" i="1"/><c r="B1"/></calcChain>'
  const file = madeFile({
    sheets: [{ rows, relations: relation('q', 'queryTable', '../queryTables/queryTable1.xml') }],
    workbook: {
      relations:
        relation('cc', 'calcChain', 'calcChain.xml') +
        '<Relationship Id="vb" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>',
    },
    parts: {
      'xl/calcChain.xml': chain,
      'xl/vbaProject.bin': Uint8Array.from([1, 2, 3, 250]),
      'xl/queryTables/queryTable1.xml':
        '<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="q" connectionId="1"/>',
      '_xmlsignatures/origin.sigs': '',
      '_xmlsignatures/sig1.xml': '<Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>',
      '_xmlsignatures/_rels/origin.sigs.rels':
        '<Relationship Id="s" Type="http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature" Target="sig1.xml"/>',
    },
    roots:
      '<Relationship Id="sg" Type="http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin" Target="_xmlsignatures/origin.sigs"/>',
    types:
      declared('xl/calcChain.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml') +
      declared(
        'xl/queryTables/queryTable1.xml',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml',
      ) +
      declared('_xmlsignatures/origin.sigs', 'application/vnd.openxmlformats-package.digital-signature-origin') +
      declared('_xmlsignatures/sig1.xml', 'application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml'),
  })
  it('F05 keeps macros and parts that it does not know, byte for byte, and names those that may hold positions', () => {
    const { book, notes } = readWorkbook(file, { title: 'Book', zone: 'UTC' })
    expect(book.unknownParts.some((p) => p.includes('queryTable'))).toBe(true)
    expect(notes).toHaveLength(2)
    put(book, 'A1', { typed: 3 })
    const saved = written(book).bytes
    expect(OfficePackage.open(saved).bytes('xl/vbaProject.bin')).toEqual(Uint8Array.from([1, 2, 3, 250]))
    expect(partIn(saved, 'xl/queryTables/queryTable1.xml')).toBe(partIn(file, 'xl/queryTables/queryTable1.xml'))
    expect(faultsIn(saved, file)).toEqual([])
  })
  it('F10 drops a signature only when something changed', () => {
    const book = opened(file)
    expect(sameFile(written(book).bytes, file)).toBe(true)
    put(book, 'A1', { typed: 3 })
    expect(pathsIn(written(book).bytes).filter((p) => p.includes('signature'))).toEqual([])
  })
  it('F02 keeps the order of calculation when only a number changed, and drops it when a formula came', () => {
    const book = opened(file)
    put(book, 'A1', { typed: 3 })
    expect(partIn(written(book).bytes, 'xl/calcChain.xml')).toBe(partIn(file, 'xl/calcChain.xml'))
    putFormula(book, 'C1', '=1', { state: 'calculated', value: 1 })
    expect(pathsIn(written(book).bytes)).not.toContain('xl/calcChain.xml')
    expect(faultsIn(written(book).bytes, file)).toEqual([])
  })
  it('F05 keeps a sheet of macros, and says that it has no cells to change', () => {
    const made = madeFile({ sheets: [{ rows }], workbook: { relations: '' } }),
      parts = OfficePackage.open(made),
      macro = 'http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet'
    parts.setBytes(
      'xl/macrosheets/sheet1.xml',
      bytesOfText(
        '<xm:macrosheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData/></xm:macrosheet>',
      ),
      'application/vnd.ms-excel.macrosheet+xml',
    )
    const id = parts.relate('xl/workbook.xml', macro, 'xl/macrosheets/sheet1.xml')
    parts.setBytes(
      'xl/workbook.xml',
      bytesOfText(
        partIn(made, 'xl/workbook.xml').replace(
          '</sheets>',
          `<sheet name="Macro1" sheetId="9" r:id="${id}"/></sheets>`,
        ),
      ),
    )
    const book = opened(parts.save(1))
    expect(book.sheets.map((s) => [s.name, holdsCells(book, s)])).toEqual([
      ['Sheet1', true],
      ['Macro1', false],
    ])
    put(book, 'A1', { typed: 2 })
    expect(partIn(written(book).bytes, 'xl/macrosheets/sheet1.xml')).toContain('macrosheet')
  })
})

describe('files of another kind', () => {
  it('F01 opens a strict file, gives it back as it was, and saves changes as a usual one', () => {
    const usual = OfficePackage.open(madeFile({ sheets: [{ rows }] })),
      pairs = [
        ['http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main'],
        [office, 'http://purl.oclc.org/ooxml/officeDocument/relationships'],
      ] as const
    const strict = new OfficePackage(
        new Map(
          usual.paths.map((p): readonly [string, Uint8Array] => [
            p,
            bytesOfText(
              pairs.reduce(
                (text, [from, to]) => text.replaceAll(from, to),
                textOfBytes(usual.bytes(p) ?? new Uint8Array()),
              ),
            ),
          ]),
        ),
      ).save(1),
      book = opened(strict)
    expect([valueAt(book, 'A1'), formulaAt(book, 'B1')]).toEqual([1, 'A1*2'])
    expect(sameFile(written(book).bytes, strict)).toBe(true)
    put(book, 'A1', { typed: 4 })
    const saved = written(book).bytes
    expect(pathsIn(saved).some((p) => partIn(saved, p).includes('purl.oclc.org'))).toBe(false)
    expect(valueAt(opened(saved), 'A1')).toBe(4)
    expect(faultsIn(saved)).toEqual([])
  })
  it('F07 finds parts whose names differ in capitals', () => {
    const parts = OfficePackage.open(madeFile({ sheets: [{ rows, relations: related('h', 'hyperlink', 'x') }] })),
      moved = new OfficePackage(
        new Map(
          parts.paths.map((p): readonly [string, Uint8Array] => [
            p.replace('xl/worksheets/sheet1.xml', 'xl/worksheets/Sheet1.xml').replace('xl/styles', 'xl/Styles'),
            parts.bytes(p) ?? new Uint8Array(),
          ]),
        ),
      ).save(1),
      book = opened(moved)
    expect(valueAt(book, 'A1')).toBe(1)
    put(book, 'A1', { typed: 4 })
    expect(valueAt(opened(written(book).bytes), 'A1')).toBe(4)
  })
})

describe('new pictures', () => {
  it('S28 puts a picture on a sheet and reads it again', () => {
    const book = opened(madeFile({ sheets: [{ rows }] })),
      [sheet] = book.sheets,
      path = Schema.decodeUnknownSync(UserText)('xl/media/image1.png'),
      zero = Schema.decodeUnknownSync(Amount)(0)
    if (sheet === undefined) throw new Error('The file has a sheet')
    book.putKept(path, Uint8Array.from([0x89, 0x50, 0x4e, 0x47]))
    book.putPart(sheet.id, 'drawings', [
      {
        id: Schema.decodeUnknownSync(DrawingId)('g_new'),
        kind: 'picture',
        name: Schema.decodeUnknownSync(UserText)('Logo'),
        about: Schema.decodeUnknownSync(UserText)('Our <logo>'),
        part: path,
        anchor: {
          from: { row: rowKey(3), column: columnKey(2), right: zero, down: zero },
          width: Schema.decodeUnknownSync(Amount)(952_500),
          height: Schema.decodeUnknownSync(Amount)(476_250),
          follows: 'place',
        },
      },
    ])
    const saved = written(book).bytes,
      again = opened(saved)
    expect(again.sheets[0]?.parts.drawings).toMatchObject([
      {
        kind: 'picture',
        name: 'Logo',
        about: 'Our <logo>',
        part: 'xl/media/image1.png',
        anchor: { from: { row: 3, column: 2 }, width: 952_500, height: 476_250, follows: 'place' },
      },
    ])
    expect(again.keptPart(path)).toEqual(Uint8Array.from([0x89, 0x50, 0x4e, 0x47]))
    expect(faultsIn(saved)).toEqual([])
    expect(sameFile(written(again).bytes, saved)).toBe(true)
  })
})
