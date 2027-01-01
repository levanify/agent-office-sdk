import { Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { isRefusal, UserText } from '@office/core'
import { bytesOfText, NotAnOfficeFile } from '@office/ooxml'
import { columnKey, rowKey } from '../model/ids.ts'
import { arrive } from './office-file.ts'
import {
  cellAt,
  faultsIn,
  formulaAt,
  madeFile,
  opened,
  partIn,
  put,
  putFormula,
  reopened,
  sameFile,
  valueAt,
  written,
} from './made-file.ts'

const texts = [
  '<si><t>plain</t></si>',
  '<si><t xml:space="preserve">  two spaces  </t></si>',
  '<si><t>line_x000D_\nnext _x005F_x000D_</t></si>',
  '<si><r><t xml:space="preserve">red </t></r><r><rPr><b/><color rgb="FFFF0000"/><sz val="14"/></rPr><t>bold</t></r></si>',
  '<si><t>\u{1F600} &amp; &lt;b&gt; &#233;</t></si>',
  `<si><t>${'x'.repeat(32_767)}</t></si>`,
  '<si><t>kana</t><rPh sb="0" eb="2"><t>reading</t></rPh></si>',
  '<si/>',
].join('')
const rows = `<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c><c r="E1" t="s"><v>4</v></c><c r="F1" t="s"><v>5</v></c><c r="G1" t="s"><v>6</v></c><c r="H1" t="s"><v>7</v></c></row><row r="2"><c r="A2"><v>1.5</v></c><c r="B2" t="b"><v>1</v></c><c r="C2" t="e"><v>#DIV/0!</v></c><c r="D2" t="inlineStr"><is><t xml:space="preserve"> inline </t></is></c><c r="E2" t="str"><v>as text</v></c><c r="F2"><v>1E-300</v></c><c r="G2" t="d"><v>2026-12-19</v></c><c r="H2"><v>0.1</v></c></row>`

describe('what a cell holds', () => {
  const file = madeFile({ sheets: [{ before: '<dimension ref="A1:H2"/>', rows }], texts }),
    book = opened(file)
  it('S01 reads every kind of text as it was typed', () => {
    expect(['A1', 'B1', 'C1', 'D1', 'E1', 'G1'].map((a) => valueAt(book, a))).toEqual([
      'plain',
      '  two spaces  ',
      'line\r\nnext _x000D_',
      'red bold',
      '\u{1F600} & <b> \u00e9',
      'kana',
    ])
    expect(valueAt(book, 'F1')).toHaveLength(32_767)
    expect(cellAt(book, 'D1')?.rich).toEqual([
      { text: 'red ' },
      { text: 'bold', font: { bold: true, colour: '#FF0000', size: 14 } },
    ])
    expect(['D2', 'E2'].map((a) => valueAt(book, a))).toEqual([' inline ', 'as text'])
  })
  it('S01 reads numbers, yes and no, errors and dates', () => {
    expect(['A2', 'B2', 'C2', 'F2', 'G2', 'H2'].map((a) => valueAt(book, a))).toEqual([
      1.5,
      true,
      { error: '#DIV/0!' },
      1e-300,
      46_375,
      0.1,
    ])
  })
  it('F03 refuses a sheet that was cut off, wherever the cut is', () => {
    const name = 'xl/worksheets/sheet1.xml',
      small = madeFile({
        sheets: [
          {
            rows: '<row r="1"><c r="A1"><v>1</v></c><c r="B1" t="inlineStr"><is><t>x y</t></is></c></row><row r="2"><c r="A2"><f>A1+1</f><v>2</v></c></row>',
          },
        ],
      }),
      whole = partIn(small, name)
    const taken = Array.from({ length: whole.trimEnd().length }, (_, n) => n).filter(
      (n) => !isRefusal(arrive(madeFile({ sheets: [{}], parts: { [name]: whole.slice(0, n) } }), 'cut.xlsx')),
    )
    expect([whole.length > 200, taken]).toEqual([true, []])
  })
  it('F01 gives back the very same file when nothing changed', () => {
    expect(sameFile(written(book).bytes, file)).toBe(true)
  })
  it('F02 leaves every other cell as it was when one changes', () => {
    const now = opened(file)
    put(now, 'A2', { typed: 7 })
    const saved = written(now).bytes
    expect(partIn(saved, 'xl/worksheets/sheet1.xml')).toBe(
      partIn(file, 'xl/worksheets/sheet1.xml').replace('<v>1.5</v>', '<v>7</v>'),
    )
    expect(partIn(saved, 'xl/sharedStrings.xml')).toBe(partIn(file, 'xl/sharedStrings.xml'))
  })
  it('S01 writes awkward text so that it comes back', () => {
    const now = opened(file),
      awkward = [
        '  spaces  ',
        '_x000D_',
        'a\r\nb\tc',
        '\u{1F468}\u200D\u{1F469}',
        'a\u0001b',
        '<&>"\'',
        '=1+1',
        "'quote",
        'y'.repeat(32_767),
        '\n',
      ]
    awkward.forEach((text, i) => {
      put(now, `J${i + 1}`, { typed: text })
    })
    const saved = written(now).bytes,
      again = opened(saved)
    expect(awkward.map((_, i) => valueAt(again, `J${i + 1}`))).toEqual(awkward)
    expect(faultsIn(saved, file)).toEqual([])
    expect(sameFile(written(now).bytes, saved)).toBe(true)
  })
  it('F12 uses a shared text again and adds new ones at the end', () => {
    const now = opened(file)
    put(now, 'A5', { typed: 'plain' })
    put(now, 'A6', { typed: 'new' })
    put(now, 'A7', { typed: 'new' })
    const sheet = partIn(written(now).bytes, 'xl/worksheets/sheet1.xml')
    expect(sheet).toContain('<c r="A5" t="s"><v>0</v></c>')
    expect(sheet).toContain('<c r="A6" t="s"><v>8</v></c>')
    expect(sheet).toContain('<c r="A7" t="s"><v>8</v></c>')
  })
})

describe('files that are not quite right', () => {
  it('F07 reads a part with prefixes and a byte order mark', () => {
    const head = '\uFEFF<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
      part = `${head}<x:dimension ref="A1:ZZ900"/><x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c><x:c r="B1" t="inlineStr"><x:is><x:t>b</x:t></x:is></x:c></x:row></x:sheetData></x:worksheet>`
    const file = madeFile({ sheets: [{}], parts: { 'xl/worksheets/sheet1.xml': part } }),
      book = opened(file)
    expect([valueAt(book, 'A1'), valueAt(book, 'B1')]).toEqual([1, 'b'])
    put(book, 'C1', { typed: true })
    const again = reopened(book)
    expect(['A1', 'B1', 'C1'].map((a) => valueAt(again, a))).toEqual([1, 'b', true])
    expect(faultsIn(written(book).bytes)).toEqual([])
  })
  it('F07 opens a file without styles, and a new style brings a part for them', () => {
    const file = madeFile({ sheets: [{ rows: '<row r="1"><c r="A1"><v>1</v></c></row>' }], styles: '' }),
      book = opened(file),
      [first] = book.styles
    expect(valueAt(book, 'A1')).toBe(1)
    if (first === undefined) throw new Error('There is always one style')
    put(book, 'A1', {
      style: book.numberOfStyle({ ...first, numberFormat: Schema.decodeUnknownSync(UserText)('0.00') }),
    })
    const saved = written(book).bytes,
      again = opened(saved)
    expect(faultsIn(saved)).toEqual([])
    expect(again.style(cellAt(again, 'A1')?.style ?? 0).numberFormat).toBe('0.00')
  })
  it('F07 reads rows and cells that do not say where they stand, and a wrong size of the sheet', () => {
    const book = opened(
      madeFile({
        sheets: [
          {
            before: '<dimension ref="A1"/>',
            rows: '<row><c><v>1</v></c><c t="inlineStr"><is><t>b</t></is></c></row><row r="5"><c r="C5"><v>3</v></c><c><v>4</v></c></row><row><c><v>5</v></c></row>',
          },
        ],
      }),
    )
    expect(['A1', 'B1', 'C5', 'D5', 'A6'].map((a) => valueAt(book, a))).toEqual([1, 'b', 3, 4, 5])
  })
  it('F07 opens a file whose cell names a shared text that is not there', () => {
    expect(() =>
      opened(
        madeFile({ sheets: [{ rows: '<row r="1"><c r="A1" t="s"><v>99</v></c></row>' }], texts: '<si><t>a</t></si>' }),
      ),
    ).not.toThrow()
  })
  it('F04 says what it cannot open', () => {
    expect(() => opened(bytesOfText('hello'))).toThrow(NotAnOfficeFile)
    expect(() => opened(Uint8Array.from([0xd0, 0xcf, 0x11, 0xe0]))).toThrow(NotAnOfficeFile)
    expect(() => opened(madeFile({ sheets: [] }))).toThrow(NotAnOfficeFile)
    expect(() => opened(madeFile({ sheets: [{}] }).slice(0, 300))).toThrow(NotAnOfficeFile)
  })
  it('F03 refuses a file that defines its own entities', () => {
    expect(() =>
      opened(
        madeFile({
          sheets: [{}],
          parts: { 'xl/worksheets/sheet1.xml': '<!DOCTYPE x [<!ENTITY a "b">]><worksheet><sheetData/></worksheet>' },
        }),
      ),
    ).toThrow()
  })
  it('S01 keeps the calendar of 1904 and dates before 1900', () => {
    const book = opened(
      madeFile({
        sheets: [{ rows: '<row r="1"><c r="A1"><v>0</v></c><c r="B1"><v>-1</v></c><c r="C1"><v>60</v></c></row>' }],
        workbook: { before: '<workbookPr date1904="1"/>' },
      }),
    )
    expect(book.calculation.date1904).toBe(true)
    put(book, 'D1', { typed: 5 })
    const again = reopened(book)
    expect(again.calculation.date1904).toBe(true)
    expect(['A1', 'B1', 'C1'].map((a) => valueAt(again, a))).toEqual([0, -1, 60])
  })
})

describe('formulas in a file', () => {
  const shared = `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*$A$1</f><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/><v>3</v></c></row>
<row r="5"><c r="A5"><f t="array" ref="A5:B6">A1:B2*2</f><v>2</v></c><c r="B5"><v>2</v></c></row><row r="6"><c r="A6"><v>4</v></c><c r="B6"><v>4</v></c></row>
<row r="8"><c r="A8" cm="1"><f t="array" ref="A8:A10">_xlfn._xlws.SORT(A1:A3)</f><v>1</v></c></row><row r="9"><c r="A9"><v>2</v></c></row><row r="10"><c r="A10"><v>3</v></c></row>
<row r="12"><c r="D12"><f t="dataTable" ref="D12:E13" dt2D="1" dtr="1" r1="A1" r2="A2"/><v>9</v></c><c r="E12"><v>8</v></c></row><row r="13"><c r="D13"><v>7</v></c><c r="E13"><v>6</v></c></row>
<row r="15"><c r="A15" t="str"><f>"a"&amp;"b"</f><v>ab</v></c><c r="B15" t="b"><f>1=1</f><v>1</v></c><c r="C15" t="e"><f>1/0</f><v>#DIV/0!</v></c><c r="D15"><f>1+</f><v>5</v></c><c r="E15"><f>A1</f></c></row>`
  const metadata = `<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`
  const file = madeFile({
      sheets: [{ rows: shared }],
      parts: { 'xl/metadata.xml': metadata },
      types:
        '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>',
      workbook: {
        relations:
          '<Relationship Id="md" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>',
      },
    }),
    book = opened(file)
  it('S04 gives each cell of a shared formula its own', () => {
    expect(['B1', 'B2', 'B3'].map((a) => formulaAt(book, a))).toEqual(['A1*$A$1', 'A2*$A$1', 'A3*$A$1'])
  })
  it('S04 tells the kinds of formulas apart, with their areas', () => {
    expect(['A5', 'A8', 'D12', 'A15'].map((a) => cellAt(book, a)?.formula?.kind)).toEqual([
      'array',
      'dynamic',
      'data_table',
      'plain',
    ])
    expect(['A5', 'B6', 'A9', 'E13'].map((a) => cellAt(book, a)?.spilledFrom !== undefined)).toEqual([
      false,
      true,
      true,
      true,
    ])
  })
  it('S04 keeps the saved results, and says when there is none', () => {
    expect(['A15', 'B15', 'C15'].map((a) => cellAt(book, a)?.result)).toEqual([
      { state: 'saved', value: 'ab' },
      { state: 'saved', value: true },
      { state: 'saved', value: { error: '#DIV/0!' } },
    ])
    expect(cellAt(book, 'E15')?.result?.state).not.toBe('saved')
  })
  it('F05 keeps a formula that it cannot read, with its result, and lists the sheet', () => {
    expect(cellAt(book, 'D15')?.formula?.parts).toEqual(['1+'])
    expect(valueAt(book, 'D15')).toBe(5)
    expect(book.unknownParts.length).toBeGreaterThan(0)
    const now = opened(file)
    put(now, 'F15', { typed: 1 })
    expect(partIn(written(now).bytes, 'xl/worksheets/sheet1.xml')).toContain('<c r="D15"><f>1+</f><v>5</v></c>')
  })
  const places = ['B1', 'B2', 'B3', 'A5', 'A8', 'D12', 'A15', 'C15']
  it('S04 keeps all of them through another save', () => {
    const now = opened(file)
    put(now, 'F1', { typed: 1 })
    const again = reopened(now)
    expect(places.map((a) => [formulaAt(again, a), cellAt(again, a)?.formula?.kind])).toEqual(
      places.map((a) => [formulaAt(book, a), cellAt(book, a)?.formula?.kind]),
    )
  })
  it('S04 moves all of them when rows went in above', () => {
    const now = opened(madeFile({ sheets: [{ rows: shared.slice(0, shared.indexOf('<row r="8">')) }] })),
      [sheet] = now.sheets,
      top = sheet?.rows.keyAt(1)
    if (sheet === undefined || top === undefined) throw new Error('The file has a sheet')
    now.insertRows(sheet.id, top, [{ first: rowKey(2_000_001), count: rowKey(2) }])
    now.moved()
    const saved = written(now).bytes,
      again = opened(saved)
    expect(['B3', 'B4', 'B5', 'A7'].map((a) => formulaAt(again, a))).toEqual([
      'A3*$A$3',
      'A4*$A$3',
      'A5*$A$3',
      'A3:B4*2',
    ])
    expect(['B3', 'B5', 'B8'].map((a) => valueAt(again, a))).toEqual([1, 3, 4])
    expect(faultsIn(saved)).toEqual([])
  })
  it('S04 writes new spilling and plain formulas as Excel does', () => {
    const now = opened(madeFile({ sheets: [{ rows: '<row r="1"><c r="A1"><v>1</v></c></row>' }] }))
    putFormula(now, 'B1', '=SUM(A1:A3)', { state: 'calculated', value: 1 })
    putFormula(now, 'C1', '=SEQUENCE(2)', { state: 'calculated', value: 1 })
    const made = cellAt(now, 'C1')?.formula,
      area = now.find('Sheet1!C1:C2')?.area
    if (made === undefined) throw new Error('The formula was put there')
    put(now, 'C1', { formula: { ...made, kind: 'dynamic', area } })
    put(now, 'C2', { spilledFrom: { row: rowKey(1), column: columnKey(3) }, result: { state: 'calculated', value: 2 } })
    const saved = written(now).bytes,
      sheet = partIn(saved, 'xl/worksheets/sheet1.xml')
    expect(sheet).toContain('<c r="B1"><f>SUM(A1:A3)</f><v>1</v></c>')
    expect(sheet).toContain('<c r="C1" cm="1"><f t="array" ref="C1:C2">_xlfn.SEQUENCE(2)</f><v>1</v></c>')
    expect(sheet).toContain('<c r="C2"><v>2</v></c>')
    expect(faultsIn(saved)).toEqual([])
    expect(cellAt(opened(saved), 'C1')?.formula?.kind).toBe('dynamic')
  })
})

it('S04 distinguishes Excel spill metadata from a value error and a calculation error', () => {
  const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata'
  const relation = (kind: string) =>
    `<Relationship Id="${kind}" Type="http://schemas.microsoft.com/office/2017/06/relationships/${kind}" Target="${kind}.xml"/>`
  const relations =
    '<Relationship Id="m" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>' +
    relation('rdRichValue') +
    relation('rdRichValueStructure')
  const parts = {
    'xl/metadata.xml': `<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:rdata="${ns}"><metadataTypes><metadataType name="XLDAPR"/><metadataType name="XLRICHVALUE"/></metadataTypes><futureMetadata name="XLRICHVALUE"><bk><extLst><ext><rdata:rvb i="1"/></ext></extLst></bk><bk><extLst><ext><rdata:rvb i="0"/></ext></extLst></bk><bk><extLst><ext><rdata:rvb i="2"/></ext></extLst></bk></futureMetadata><valueMetadata><bk><rc t="2" v="0"/></bk><bk><rc t="2" v="1"/></bk><bk><rc t="2" v="2"/></bk><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>`,
    'xl/rdRichValueStructure.xml': `<rvStructures xmlns="${ns}"><s t="_error"><k n="subType" t="i"/><k n="errorType" t="i"/></s><s t="_error"><k n="errorType" t="i"/><k n="colOffset" t="i"/><k n="rwOffset" t="i"/></s></rvStructures>`,
    'xl/rdRichValue.xml': `<rvData xmlns="${ns}"><rv s="1"><v>8</v><v>1</v><v>0</v></rv><rv s="0"><v>3</v><v>13</v></rv><rv s="0"><v>1</v><v>2</v></rv></rvData>`,
  }
  const cells = [1, 2, 3, 4, 5].map((mark) => `<c r="A${mark}" t="e" vm="${mark}"><f>1+"x"</f><v>#VALUE!</v></c>`)
  const file = madeFile({
    sheets: [{ rows: cells.map((cell, i) => `<row r="${i + 1}">${cell}</row>`).join('') }],
    workbook: { relations },
    parts,
  })
  const book = opened(file)
  expect(['A1', 'A2', 'A3', 'A4', 'A5'].map((address) => valueAt(book, address))).toEqual([
    { error: '#CALC!' },
    { error: '#SPILL!' },
    { error: '#VALUE!' },
    { error: '#VALUE!' },
    { error: '#VALUE!' },
  ])
})

it('S04 reads the empty formulas that Excel writes in the cells of a spill, when it calculates in loops', () => {
  const rows = `<row r="1"><c r="A1" cm="1"><f t="array" ref="A1:A3">_xlfn.SEQUENCE(3)</f><v>1</v></c></row><row r="2"><c r="A2"><f ca="1"/><v>2</v></c></row><row r="3"><c r="A3"><f ca="1"/><v>3</v></c></row>`,
    book = opened(madeFile({ sheets: [{ rows }] }))
  expect(['A1', 'A2', 'A3'].map((a) => valueAt(book, a))).toEqual([1, 2, 3])
  expect(['A2', 'A3'].map((a) => cellAt(book, a)?.formula)).toEqual([undefined, undefined])
  expect(['A1', 'A2', 'A3'].map((a) => cellAt(book, a)?.spilledFrom !== undefined)).toEqual([false, true, true])
})
