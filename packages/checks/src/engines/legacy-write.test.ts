import { isRefusal, type Refusal } from '@office/core'
import { bytesOfText, OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { oldWorkbook, streamsIn } from './old-workbook.ts'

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
  if (isRefusal(item)) throw Error(item.message)
  return item
}
type Book = ReturnType<typeof workbooks.create>
function send(
  book: Omit<Book, 'exportXls'> & {
    readonly exportXls?: (copy: 'full' | 'numbers' | 'refresh', place?: string) => ReturnType<Book['exportOffice']>
  },
  copy: 'full' | 'numbers' | 'refresh' = 'full',
  place?: string,
) {
  expect(book).toHaveProperty('exportXls')
  const output = book.exportXls?.(copy, place)
  if (output === undefined) throw Error('Missing XLS output')
  return output
}
function sample() {
  const book = workbooks.create('Orders', host())
  value(
    book.edit([
      { edit: 'addSheet', name: 'Total cost' },
      { edit: 'setCells', at: 'Sheet1!A1', values: [[2, 4, '=SUM($A$1:B1)', '=IF(C1>5,"yes","no")', true, '=1/0']] },
      { edit: 'setCells', at: "'Total cost'!A1", values: [['=Sheet1!$C1*3', '=IFERROR(1/0,8)', '=A1/2']] },
    ]),
  )
  return book
}
const read = (book: Book, at: string) => value(value(book.range(at)).read()).cells[0]?.map((c) => c.error ?? c.value)
it('F01 writes a real XLS stream with typed caches and editable references to the first sheet [cap:SH-75]', () => {
  const book = sample()
  try {
    const revision = book.revision
    const output = value(send(book))
    expect(output).toMatchObject({ ending: 'xls', type: 'application/vnd.ms-excel', notCurrent: [] })
    expect(output.notes?.join(' ')).toMatch(/cached/i)
    expect(output.notes?.join(' ')).toMatch(/format/i)
    expect(value(send(book)).bytes).toEqual(output.bytes)
    expect(book.revision).toBe(revision)
    expect(Array.from(output.bytes.subarray(0, 8))).toEqual([208, 207, 17, 224, 161, 177, 26, 225])
    expect([...(streamsIn(output.bytes)?.keys() ?? [])]).toEqual(['Workbook'])
    const source = oldWorkbook(output.bytes)
    expect(source?.sheets.map((sheet) => sheet.name)).toEqual(['Sheet1', 'Total cost'])
    expect(source?.sheets[0]?.results).toEqual(
      new Map<string, string | number>([
        ['1/3', 6],
        ['1/4', 'yes'],
        ['1/6', '#DIV/0!'],
      ]),
    )
    expect(source?.sheets[1]?.results).toEqual(
      new Map([
        ['1/1', 18],
        ['1/3', 9],
      ]),
    )
    const copy = value(workbooks.importOffice(output.bytes, 'Orders.xls', host()))
    try {
      value(value(copy.range('Sheet1!B1')).set([[1]]))
      expect(read(copy, 'Sheet1!A1:F1')).toEqual([2, 1, 3, 'no', true, '#DIV/0!'])
      expect(read(copy, "'Total cost'!A1:C1")).toEqual([9, 8, 4.5])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
  expect(send(book)).toHaveProperty('refused', 'deleted')
})
it('F11 keeps only the requested worksheet, discloses frozen links and removes formulas from a numbers copy [cap:SH-75]', () => {
  const book = sample()
  try {
    const output = value(send(book, 'full', 'Total cost'))
    const source = oldWorkbook(output.bytes)
    expect(source?.sheets.map((sheet) => sheet.name)).toEqual(['Total cost'])
    expect(source?.sheets[0]?.results).toEqual(new Map([['1/3', 9]]))
    expect(output.notes?.join(' ')).toMatch(/cached/i)
    const copy = value(workbooks.importOffice(output.bytes, 'Selected.xls', host()))
    try {
      expect(read(copy, "'Total cost'!A1:C1")).toEqual([18, 8, 9])
      value(value(copy.range("'Total cost'!A1")).set([[7]]))
      expect(read(copy, "'Total cost'!A1:C1")).toEqual([7, 8, 3.5])
    } finally {
      copy.dispose()
    }
    const numbers = oldWorkbook(value(send(book, 'numbers')).bytes)
    expect(numbers?.sheets.map((sheet) => sheet.results.size)).toEqual([0, 0])
    expect(send(book, 'full', 'Lost')).toHaveProperty('refused', 'invalid')
    expect(send(book, 'refresh')).toHaveProperty('refused', 'invalid')
    value(book.edit([{ edit: 'setHidden', rows: 'Sheet1!1:1', hidden: true }]))
    expect(send(book)).toHaveProperty('refused', 'unsupported')
  } finally {
    book.dispose()
  }
})
it('F02 preserves long Unicode text across multiple XLS continuation records through the final cell [cap:SH-75]', () => {
  const book = workbooks.create('Boundary', host())
  try {
    const text = 'a'.repeat(4106) + '🛶夏'.repeat(8000)
    value(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values: [[text, 'Tail', text]] },
        { edit: 'setCells', at: 'Sheet1!IV65536', values: [[34]] },
      ]),
    )
    const output = value(send(book))
    const copy = value(workbooks.importOffice(output.bytes, 'Boundary.xls', host()))
    try {
      expect(read(copy, 'Sheet1!A1:C1')).toEqual([text, 'Tail', text])
      expect(read(copy, 'Sheet1!IV65536')).toEqual([34])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F04 preflights legacy row and column overflow without changing the source workbook [cap:SH-75]', () => {
  for (const [address, limit] of [
    ['Sheet1!A65537', /65,?536/],
    ['Sheet1!IW1', /256/],
  ] as const) {
    const book = workbooks.create('Outside', host())
    try {
      value(value(book.range(address)).set([[42]]))
      const revision = book.revision
      const output = send(book)
      expect(output).toHaveProperty('refused', 'too_large')
      expect(output).toHaveProperty('message', expect.stringMatching(limit))
      expect(output).not.toHaveProperty('bytes')
      expect(book.revision).toBe(revision)
      expect(read(book, address)).toEqual([42])
    } finally {
      book.dispose()
    }
  }
})
it('F04 counts 4001 used cell styles before dropping formatting for XLS [cap:SH-75]', () => {
  const source = workbooks.create('Styles', host())
  try {
    const pack = OfficePackage.open(value(source.exportOffice()).bytes)
    const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    const ids = Array.from({ length: 4001 }, (_, index) => index)
    const formats = ids.map((i) => `<numFmt numFmtId="${i + 164}" formatCode="0&quot;${i}&quot;"/>`).join('')
    const styles = ids.map((i) => `<xf numFmtId="${i + 164}" applyNumberFormat="1"/>`).join('')
    pack.setBytes(
      'xl/styles.xml',
      bytesOfText(
        `<styleSheet xmlns="${ns}"><numFmts count="4001">${formats}</numFmts><cellXfs count="4001">${styles}</cellXfs></styleSheet>`,
      ),
    )
    const rows = ids.map((i) => `<row r="${i + 1}"><c r="A${i + 1}" s="${i}"><v>${i}</v></c></row>`).join('')
    pack.setBytes(
      'xl/worksheets/sheet1.xml',
      bytesOfText(`<worksheet xmlns="${ns}"><sheetData>${rows}</sheetData></worksheet>`),
    )
    const book = value(workbooks.importOffice(pack.save(), 'Styles.xlsx', host()))
    try {
      expect(read(book, 'Sheet1!A4001')).toEqual([4000])
      const output = send(book)
      expect(output).toHaveProperty('refused', 'too_large')
      expect(output).toHaveProperty('message', expect.stringMatching(/4,?000.*style/i))
      expect(output).not.toHaveProperty('bytes')
    } finally {
      book.dispose()
    }
  } finally {
    source.dispose()
  }
})
