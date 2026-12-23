import { isRefusal, type Refusal } from '@office/core'
import { bytesOfText, packFiles, unpackFiles, textOfBytes } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

const type = 'application/vnd.oasis.opendocument.spreadsheet'
const base = 'urn:oasis:names:tc:opendocument:xmlns:'
function input(content: string, extra = '', dialect = base + 'of:1.2') {
  const manifest = `<m:manifest xmlns:m="${base}manifest:1.0"><m:file-entry m:full-path="/" m:media-type="${type}"/><m:file-entry m:full-path="content.xml" m:media-type="text/xml">${extra}</m:file-entry></m:manifest>`
  const document = `<d:document-content xmlns:d="${base}office:1.0" xmlns:t="${base}table:1.0" xmlns:x="${base}text:1.0" xmlns:f="${dialect}"><d:body><d:spreadsheet>${content}</d:spreadsheet></d:body></d:document-content>`
  return packFiles([
    { path: 'mimetype', bytes: bytesOfText(type), squeeze: false },
    { path: 'content.xml', bytes: bytesOfText(document), squeeze: true },
    { path: 'META-INF/manifest.xml', bytes: bytesOfText(manifest), squeeze: true },
  ])
}
function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-20T11:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'row' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw new Error(item.message)
  return item
}
const table = (rows: string) => `<t:table t:name="Cash flow">${rows}</t:table>`
const n = (v: number) => `<t:table-cell d:value-type="float" d:value="${v}"/>`
const bookData =
  table(`<t:table-row t:number-rows-repeated="2">
<t:table-cell d:value-type="float" d:value="3" t:number-columns-repeated="2"/>
<t:table-cell d:value-type="float" d:value="6" t:formula="f:=SUM([.A1:.B1])"/>
<t:table-cell d:value-type="date" d:date-value="2024-02-29"/>
<t:table-cell d:value-type="boolean" d:boolean-value="true"/>
<t:table-cell d:value-type="string"><x:p>=rate<x:s x:c="2"/>A&amp;B<x:tab/>end</x:p><x:p>next</x:p></t:table-cell>
</t:table-row><t:table-row t:number-rows-repeated="1048574"><t:table-cell t:number-columns-repeated="16384"/></t:table-row>`) +
  `<t:table t:name="Totals"><t:table-row>
<t:table-cell d:value-type="float" d:value="12" t:formula="f:=SUM(Flows)"/>
<t:table-cell d:value-type="float" d:value="9" t:formula="f:=SUM([$'Cash flow'.$B$1];[$'Cash flow'.C2])"/>
<t:table-cell d:value-type="string" d:string-value="a;b" t:formula="f:=IF([.A1]&gt;10;&quot;a;b&quot;;&quot;c,d&quot;)"/>
</t:table-row></t:table>
<t:named-expressions><t:named-range t:name="Flows" t:base-cell-address="$'Cash flow'.$A$1" t:cell-range-address="$'Cash flow'.$C$1:.$C$2"/></t:named-expressions>`
type Book = ReturnType<typeof workbooks.create>
const read = (book: Book, address: string) =>
  value(value(book.range(address)).read()).cells.map((row) => row.map((c) => c.error ?? c.value))
function open(data: Uint8Array) {
  const result = workbooks.importOffice(data, 'Plan.ODS', host())
  expect(result).not.toHaveProperty('refused')
  return value(result)
}
function send(
  book: Omit<Book, 'exportOds'> & { readonly exportOds?: Book['exportOffice'] },
  copy?: 'full' | 'numbers',
) {
  expect(book).toHaveProperty('exportOds')
  const result = book.exportOds?.(copy)
  if (result === undefined) throw new Error('Missing ODS response')
  return result
}
function exported(book: Book, copy: 'full' | 'numbers' = 'full') {
  const output = value(send(book, copy))
  expect(output).toMatchObject({ type, ending: 'ods', notCurrent: [] })
  return output.bytes
}
const content = (bytes: Uint8Array) => textOfBytes(unpackFiles(bytes).get('content.xml') ?? new Uint8Array())
it('F01 expands ODS repeats, translates named ranges and reopens edited dates and relative formulas [cap:SH-79]', () => {
  const book = open(input(bookData))
  try {
    value(book.recalculate())
    expect(read(book, "'Cash flow'!A1:F1")).toEqual([[3, 3, 6, 45351, true, '=rate  A&B\tend\nnext']])
    expect(read(book, 'Totals!A1:C1')).toEqual([[12, 9, 'a;b']])
    value(value(book.range("'Cash flow'!B2")).set([[-2]]))
    expect(read(book, 'Totals!A1:C1')).toEqual([[7, 4, 'c,d']])
    value(book.undo())
    expect(read(book, 'Totals!A1:C1')).toEqual([[12, 9, 'a;b']])
    value(book.redo())
    const revision = book.revision
    const data = exported(book)
    expect(exported(book)).toEqual(data)
    expect(book.revision).toBe(revision)
    expect(content(data)).toContain('office:date-value="2024-02-29"')
    expect(content(data)).toContain('table:named-range')
    expect(content(data)).toContain('of:=SUM([.A2:.B2])')
    const copy = open(data)
    try {
      value(value(copy.range("'Cash flow'!B1")).set([[8]]))
      expect(read(copy, 'Totals!A1:C1')).toEqual([[12, 9, 'a;b']])
      expect(read(copy, "'Cash flow'!D2:F2")).toEqual([[45351, true, '=rate  A&B\tend\nnext']])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F11 gives a stored ODS media type and a numbers copy without formulas or names [cap:SH-79]', () => {
  const book = workbooks.create('Summary', host())
  try {
    value(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[4, 5, '=SUM(A1,B1)']] }]))
    value(book.edit([{ edit: 'setName', name: 'Costs', means: '=Sheet1!$A$1:$B$1' }]))
    const data = exported(book, 'numbers')
    expect(data.slice(8, 10)).toEqual(new Uint8Array(2))
    expect(textOfBytes(data.slice(30, 38))).toBe('mimetype')
    expect(textOfBytes(data.slice(38, 38 + type.length))).toBe(type)
    expect(content(data)).not.toContain('table:formula')
    expect(content(data)).not.toContain('table:named-range')
    const copy = open(data)
    try {
      value(value(copy.range('Sheet1!A1')).set([[40]]))
      expect(read(copy, 'Sheet1!C1')).toEqual([[9]])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
  expect(send(book)).toHaveProperty('refused', 'deleted')
})
it('F06 keeps unsupported ODS formulas inert and explains the cache conversion [cap:SH-79]', () => {
  const data = table(
    `<t:table-row><t:table-cell d:value-type="float" d:value="41" t:formula="f:=SUM([.B1])"/>${n(8)}</t:table-row>`,
  )
  const book = open(input(data, '', 'urn:unsupported'))
  try {
    expect(book.notes.join(' ')).toMatch(/cached/i)
    value(book.recalculate())
    expect(read(book, "'Cash flow'!A1")).toEqual([[41]])
    expect(content(exported(book))).not.toContain('table:formula')
  } finally {
    book.dispose()
  }
})
it('F03 rejects bad ODS dimensions, excessive repeated payloads, duplicate names and encryption [cap:SH-79]', () => {
  const row = `<t:table-row>${n(1)}</t:table-row>`
  const invalid = [
    input(table(row.replace('row>', 'row t:number-rows-repeated="0">'))),
    input(table(row.replace('row>', 'row t:number-rows-repeated="200001">'))),
    input(table(row.replace('cell ', 'cell t:number-columns-repeated="16385" '))),
    input(table(row) + table(row)),
    input(table(row), '<m:encryption-data/>'),
    input(table('<t:table-row><t:table-cell d:value-type="date" d:date-value="2023-02-29"/></t:table-row>')),
  ]
  for (const data of invalid) {
    const result = workbooks.importOffice(data, 'Bad.ods', host())
    expect(result).toHaveProperty('refused', 'invalid')
    expect(result).toHaveProperty('message', expect.stringMatching(/ODS/))
  }
})
it('F01 keeps the error that an ODS cell shows instead of opening it as empty text [cap:SH-79]', () => {
  const failed = (formula: string, shown: string) =>
    `<t:table-cell t:formula="f:=${formula}" d:value-type="string" d:string-value=""><x:p>${shown}</x:p></t:table-cell>`
  const book = open(
    input(
      table(
        `<t:table-row>${n(3)}${failed('[.A1]/0', '#DIV/0!')}${failed('ORG.LIBREOFFICE.FOURIER([.A1])', '#N/A')}${failed('ORG.LIBREOFFICE.FOURIER([.A1])', 'Err:502')}<t:table-cell t:formula="f:=&quot;&quot;" d:value-type="string" d:string-value=""><x:p/></t:table-cell></t:table-row>`,
      ),
    ),
  )
  try {
    expect(read(book, "'Cash flow'!A1:E1")).toEqual([[3, '#DIV/0!', '#N/A', 'Err:502', '']])
  } finally {
    book.dispose()
  }
})
it('F01 writes the style part and the calculation settings that Excel asks for in an ODS file [cap:SH-79]', () => {
  const book = open(input(bookData))
  try {
    for (const copy of ['full', 'numbers'] as const) {
      const bytes = exported(book, copy),
        files = unpackFiles(bytes),
        text = (path: string) => textOfBytes(files.get(path) ?? new Uint8Array())
      expect([...files.keys()]).toEqual(['mimetype', 'META-INF/manifest.xml', 'content.xml', 'styles.xml'])
      expect(text('META-INF/manifest.xml')).toContain(
        '<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>',
      )
      expect(text('styles.xml')).toMatch(
        /^<\?xml [^>]*\?>\s*<office:document-styles [^>]*office:version="1\.3"[^>]*><office:styles\/><\/office:document-styles>\s*$/,
      )
      expect(text('content.xml')).toContain(
        '<office:spreadsheet><table:calculation-settings table:use-regular-expressions="false"/><table:table ',
      )
      expect(read(open(bytes), "'Cash flow'!A1:C1")).toEqual([[3, 3, 6]])
    }
  } finally {
    book.close()
  }
})
