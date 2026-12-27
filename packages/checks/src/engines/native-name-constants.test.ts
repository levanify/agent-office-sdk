import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { legacyFixture } from './legacy-fixture.ts'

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

function source() {
  const book = workbooks.create('Constants', host())
  value(
    book.edit([
      { edit: 'setName', name: 'Adjustment', means: '=-2.5' },
      { edit: 'setName', name: 'BaseRate', means: '=(5+3)*25%' },
      { edit: 'setName', name: 'Banner', means: '="西"&"""A"""' },
      { edit: 'setName', name: 'Included', means: '=3<4' },
      { edit: 'setName', name: 'Discounted', means: '=TRUE' },
      { edit: 'setName', name: 'OtherTitle', means: '="Quiet constant"' },
      { edit: 'setName', name: 'LookupValue', means: '=ABS(-9)' },
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [['=baseRate+Adjustment', '=IF(Included,Banner,"off")', '=Discounted', '=LookupValue']],
      },
    ]),
  )
  return book
}
function output(copy: 'full' | 'numbers' = 'full', sheet?: string) {
  const book = source()
  try {
    return value(book.exportXlsb(copy, sheet)).bytes
  } finally {
    book.dispose()
  }
}
function globals(bytes: Uint8Array) {
  const data = OfficePackage.open(bytes).bytes('xl/workbook.bin')
  if (data === undefined) throw Error('Missing binary workbook stream')
  return Buffer.from(data)
}
function read(book: Book) {
  return value(value(book.range('Sheet1!A1:D1')).read()).cells[0]?.map((c) => c.error ?? c.value)
}
function recalculate(book: Book) {
  const initial = [-0.5, '西"A"', true, 9]
  expect(read(book)).toEqual(initial)
  value(book.recalculate())
  expect(read(book)).toEqual(initial)
  value(
    book.edit([
      { edit: 'setName', name: 'baserate', means: '=7' },
      { edit: 'setName', name: 'Included', means: '=FALSE' },
      { edit: 'setName', name: 'Discounted', means: '=FALSE' },
      { edit: 'setName', name: 'LookupValue', means: '=1' },
    ]),
  )
  expect(read(book)).toEqual([4.5, 'off', false, 9])
  value(book.undo())
  expect(read(book)).toEqual(initial)
}
function reopen() {
  const book = value(workbooks.importOffice(output(), 'Offers.xlsb', host()))
  try {
    recalculate(book)
    const modern = value(workbooks.importOffice(value(book.exportOffice()).bytes, 'Offers.xlsx', host()))
    try {
      recalculate(modern)
      value(modern.edit([{ edit: 'setName', name: 'Banner', means: '="Updated"' }]))
      return read(modern)
    } finally {
      modern.dispose()
    }
  } finally {
    book.dispose()
  }
}
it('F02 keeps named constants, signs and arithmetic editable after XLSB and XLSX conversion [cap:SH-78]', () => {
  expect(reopen()).toEqual([-0.5, 'Updated', true, 9])
})
function inspect() {
  const stream = globals(output())
  const has = (s: string) => stream.includes(Buffer.from(s, 'utf16le'))
  expect(has('BaseRate')).toBe(true)
  expect(has('Adjustment')).toBe(true)
  expect(has('LookupValue')).toBe(false)
  expect(has('Quiet constant')).toBe(true)
  const negative = Buffer.alloc(10)
  negative[0] = 0x1f
  negative.writeDoubleLE(2.5, 1)
  negative[9] = 0x13
  expect(stream.includes(negative)).toBe(true)
  return stream.includes(Buffer.from([30, 5, 0, 30, 3, 0, 3, 21, 30, 25, 0, 20, 5]))
}
it('F01 carries original numeric operands and operators in XLSB name records [cap:SH-78]', () => {
  expect(inspect()).toBe(true)
})
it('F11 excludes named constants on single-sheet and numbers-only XLSB copies [cap:SH-78]', () => {
  for (const bytes of [output('full', 'Sheet1'), output('numbers')]) {
    const data = globals(bytes)
    for (const text of ['Quiet constant', 'OtherTitle', 'BaseRate', 'Adjustment', 'LookupValue'])
      expect(data.includes(Buffer.from(text, 'utf16le'))).toBe(false)
    const book = value(workbooks.importOffice(bytes, 'Copy.xlsb', host()))
    try {
      expect(read(book)).toEqual([-0.5, '西"A"', true, 9])
      value(book.edit([{ edit: 'setName', name: 'BaseRate', means: '=99' }]))
      expect(read(book)).toEqual([-0.5, '西"A"', true, 9])
    } finally {
      book.dispose()
    }
  }
})
function nameRecord(name: string, formula: Buffer, flag = 0) {
  const record = Buffer.alloc(19 + name.length + formula.length)
  record.writeUInt16LE(0x18)
  record.writeUInt16LE(record.length - 4, 2)
  record.writeUInt16LE(flag, 4)
  record.writeUInt8(name.length, 7)
  record.writeUInt16LE(formula.length, 8)
  record.write(name, 19, 'ascii')
  formula.copy(record, 19 + name.length)
  return record
}
function legacy(index: number) {
  const bytes = legacyFixture()
  const old = Buffer.from([0x25, 0, 0, 0, 0, 0, 0, 2, 192, 0x19, 16, 0, 0])
  const cell = bytes.indexOf(old)
  if (cell < 0) throw Error('No cash formula')
  const loss = Buffer.alloc(10)
  loss[0] = 0x1f
  loss.writeDoubleLE(2.5, 1)
  loss[9] = 19
  const names = Buffer.concat([
    nameRecord('Hidden', Buffer.from([30, 50, 0]), 1),
    nameRecord('Adjustment', loss),
    nameRecord('BaseRate', Buffer.from([30, 5, 0, 30, 3, 0, 3, 21, 30, 25, 0, 20, 5])),
    nameRecord('IndirectAmount', Buffer.from([30, 2, 0, 0x41, 24, 0])),
    nameRecord(
      'Banner',
      Buffer.concat([Buffer.from([23, 1, 1]), Buffer.from('西', 'utf16le'), Buffer.from([23, 1, 0, 65, 8])]),
    ),
    nameRecord('Included', Buffer.from([30, 3, 0, 30, 4, 0, 9])),
  ])
  bytes.set([0x43, index, 0, 0, 0, 0x43, 3, 0, 0, 0, 3, 21, 21], cell)
  const tab = bytes.indexOf(Buffer.from([0x85, 0, 12, 0]), 1536)
  if (tab < 0) throw Error('Missing tab')
  const offset = bytes.readUInt32LE(tab + 4)
  const insert = 1536 + offset - 4
  bytes.writeUInt32LE(offset + names.length, tab + 4)
  bytes.copyWithin(insert + names.length, insert, bytes.length - names.length)
  bytes.set(names, insert)
  return value(workbooks.importOffice(bytes, 'Rates.xls', host()))
}
function check(book: Book) {
  const amount = () => value(value(book.range('Plan!D1')).read()).cells[0]?.[0]?.value
  value(book.recalculate())
  expect(amount()).toBe(-0.5)
  value(book.edit([{ edit: 'setName', name: 'BaseRate', means: '=7' }]))
  expect(amount()).toBe(4.5)
  value(book.undo())
  expect(amount()).toBe(-0.5)
  value(value(book.range('Plan!A6')).set([['=IF(Included,Banner,"off")']]))
  expect(value(value(book.range('Plan!A6')).read()).cells[0]?.[0]?.value).toBe('西A')
}
it('F02 reads independent XLS arithmetic, Boolean and mixed-width text name records through edit, undo and modern conversion [cap:SH-74]', () => {
  const book = legacy(2)
  try {
    expect(value(value(book.range('Plan!D1')).read()).cells[0]?.[0]?.value).toBe(8.75)
    check(book)
    const modern = value(workbooks.importOffice(value(book.exportOffice()).bytes, 'Names.xlsx', host()))
    try {
      check(modern)
    } finally {
      modern.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F02 keeps hidden and function-based XLS names live without shifting visible indices [cap:SH-74]', () => {
  for (const [index, answer] of [
    [1, 52],
    [4, 4],
  ] as const) {
    const book = legacy(index)
    try {
      expect(value(value(book.range('Plan!D1')).read()).cells[0]?.[0]?.value).toBe(8.75)
      value(book.recalculate())
      const cell = value(value(book.range('Plan!D1')).read()).cells[0]?.[0]
      expect(cell?.value).toBe(answer)
      expect(cell?.formula).toBeDefined()
    } finally {
      book.dispose()
    }
  }
})
