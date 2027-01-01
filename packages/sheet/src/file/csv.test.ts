import { Result, Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { UserText } from '@office/core'
import { NumberFormats } from '@office/draw'
import { bytesOfText } from '@office/ooxml'
import { randomFrom } from '../changing/random-edits.ts'
import type { Scalar } from '../model/cell.ts'
import { SheetId } from '../model/ids.ts'
import { plainStyle } from '../model/style.ts'
import { readCsv, TooFarApart, writeCsv } from './csv.ts'
import { emptyWorkbook } from './empty-workbook.ts'
import { cellAt, put, valueAt } from './made-file.ts'
import { leaveAsCsv } from './office-file.ts'

const read = (text: string | Uint8Array): readonly (readonly Scalar[])[] => {
  const book = readCsv(typeof text === 'string' ? bytesOfText(text) : text, 'Data'),
    used = book.sheets[0]?.used ?? { rows: 0, columns: 0 }
  return Array.from({ length: used.rows }, (_, r) =>
    Array.from({ length: used.columns }, (_unused, c) => valueAt(book, `${String.fromCharCode(65 + c)}${r + 1}`)),
  )
}
const wide = (text: string, big: boolean): number[] =>
  Array.from({ length: text.length }, (_, i) => text.charCodeAt(i)).flatMap((n) =>
    big ? [n >> 8, n & 255] : [n & 255, n >> 8],
  )

describe('a file with separated values', () => {
  it('T14 reads quotes, line breaks and empty fields', () => {
    expect(read('a,"b ""c"" d","x\r\ny"\r\n,,\r\n"1,5",,z')).toEqual(
      [
        ['a', 'b "c" d', 'x\r\ny'],
        [null, null, null],
        ['1,5', null, 'z'],
      ].map((r, i) => (i === 2 ? ['1,5', null, 'z'] : r)),
    )
  })
  it('T14 finds the separator, also when the file names it', () => {
    expect(read('a;b;c\n1;2,5;3')).toEqual([
      ['a', 'b', 'c'],
      [1, 2.5, 3],
    ])
    expect(read('a\tb\n1\t2')).toEqual([
      ['a', 'b'],
      [1, 2],
    ])
    expect(read('sep=|\na,b|c')).toEqual([['a,b', 'c']])
  })
  it('T14 reads every usual encoding', () => {
    const text = 'é,ñ'
    expect(read(bytesOfText(`\uFEFF${text}`))).toEqual([['é', 'ñ']])
    expect(read(Uint8Array.from([0xff, 0xfe, ...wide(text, false)]))).toEqual([['é', 'ñ']])
    expect(read(Uint8Array.from([0xfe, 0xff, ...wide(text, true)]))).toEqual([['é', 'ñ']])
    expect(read(Uint8Array.from(wide('ab,cd', false)))).toEqual([['ab', 'cd']])
    expect(read(Uint8Array.from([0xe9, 0x2c, 0x80, 0x2c, 0x93, 0x78, 0x94]))).toEqual([['é', '€', '“x”']])
  })
  it('T14 takes only clear numbers, and keeps the rest as text', () => {
    expect(read('1,-2.5,007,+65 123,1234567890123456,2E10,1.5E+3,12%,TRUE,#N/A,(5)')).toEqual([
      [1, -2.5, '007', '+65 123', '1234567890123456', '2E10', 1500, 0.12, true, { error: '#N/A' }, '(5)'],
    ])
    expect(read('a,"1,234"')).toEqual([['a', '1,234']])
    expect(read('a,"1,234",2.5')).toEqual([['a', 1234, 2.5]])
    expect(read('a;1.234;2,5')).toEqual([['a', 1234, 2.5]])
    expect(read('a;1.234')).toEqual([['a', '1.234']])
  })
  it('T14 takes only dates that can mean one day', () => {
    expect(read('2026-12-19,2026-02-30,03/04/2026,1900-01-01,2026-12-19 06:00')).toEqual([
      [46_375, '2026-02-30', '03/04/2026', 1, 46_375.25],
    ])
    const book = readCsv(bytesOfText('2026-12-19'), 'Data')
    expect(book.style(cellAt(book, 'A1')?.style ?? 0).numberFormat).toBe('yyyy-mm-dd')
  })
  it('T14 never makes a formula, and guards text that looks like one', () => {
    expect(read('=1+1,@x,-a')).toEqual([['=1+1', '@x', '-a']])
    const book = emptyWorkbook('Data'),
      texts = ['=HYPERLINK("x")', '+1', '-a', '@x', '\tx', "'=a", "'plain", 'a,b']
    texts.forEach((typed, i) => {
      put(book, `A${i + 1}`, { typed })
    })
    put(book, 'B1', { typed: -5 })
    const sheet = book.sheets[0]?.id
    if (sheet === undefined) throw new Error('It has a sheet')
    const csv = Result.getOrThrow(writeCsv(book, sheet)),
      lines = csv.split('\r\n')
    expect(lines[0]).toBe(`"'=HYPERLINK(""x"")",-5`)
    expect(lines.slice(1, 4)).toEqual(["'+1,", "'-a,", "'@x,"])
    expect(read(csv).map((r) => r[0])).toEqual(texts)
  })
  it('T14 writes dates so that everybody reads the same day, and numbers in full', () => {
    const book = emptyWorkbook('Data'),
      date = book.numberOfStyle({ ...plainStyle(), numberFormat: Schema.decodeUnknownSync(UserText)('d/m/yy') }),
      rounded = book.numberOfStyle({ ...plainStyle(), numberFormat: Schema.decodeUnknownSync(UserText)('0.0') }),
      hours = book.numberOfStyle({ ...plainStyle(), numberFormat: Schema.decodeUnknownSync(UserText)('[h]:mm') })
    put(book, 'A1', { typed: 46_375, style: date })
    put(book, 'B1', { typed: 46_375.25, style: date })
    put(book, 'C1', { typed: 1.23456, style: rounded })
    put(book, 'D1', { typed: 1.5, style: hours })
    put(book, 'E1', { typed: -3, style: date })
    const sheet = book.sheets[0]?.id
    expect(sheet === undefined ? '' : Result.getOrThrow(writeCsv(book, sheet))).toBe(
      '2026-12-19,2026-12-19 06:00:00,1.23456,36:00,-3\r\n',
    )
  })
  it('T14 reads small percentages, and keeps what is too large or too small for a number as text', () => {
    expect(read('0.0000001%,0.07%,12%,1.5E-9%')).toEqual([[1e-9, 0.0007, 0.12, 1.5e-11]])
    expect(read('1E+310,-1E+310,1E+310%,1E-400,0E+10')).toEqual([['1E+310', '-1E+310', '1E+310%', '1E-400', 0]])
  })
  it('T14 keeps the difference between an empty text and an empty cell, there and back', () => {
    for (const text of ['a,"",c\r\n', 'a,""\r\n', '""\r\n', 'a,""\r\nb,\r\n', 'a,,c\r\n']) {
      const book = readCsv(bytesOfText(text), 'Data'),
        [sheet] = book.sheets
      expect(sheet === undefined ? '' : Result.getOrThrow(writeCsv(book, sheet.id))).toBe(text)
    }
  })
})

describe('what we write, read again', () => {
  const pick = <T>(random: (below: number) => number, list: readonly T[]): T => {
    const one = list[random(list.length)]
    if (one === undefined) throw new Error('An empty list')
    return one
  }
  const twice = (book: ReturnType<typeof emptyWorkbook>): ReturnType<typeof emptyWorkbook> => {
    const left = leaveAsCsv(book, book.sheets[0]?.id ?? Schema.decodeUnknownSync(SheetId)('w_0'))
    if ('refused' in left) throw new Error(left.message)
    return readCsv(left.bytes, 'Data')
  }
  it('T14 T15 every value comes back as it was, and as the same kind of value', () => {
    const letters = [
      'Rent',
      'a|b|c',
      'x;y',
      'tab\there',
      'sep=;',
      ' 42 ',
      'line\nbreak',
      'say "x"',
      "'quoted",
      "'42",
      "''=1",
      'é €',
      '-',
      '=1+1',
      '+5',
      '@x',
      '\tx',
      '1,234',
      '1,234.50',
      '42',
      '-3.5',
      '007',
      '12345678901234567890',
      '4111111111111111',
      '1.5E+3',
      '2E10',
      '12%',
      '3E-308%',
      '2026-12-19',
      '2026-02-30',
      '12:30',
      'TRUE',
      'false',
      '#N/A',
      '2024',
      '',
      '0.1234567890123456789',
    ]
    const formats = ['General', '0.00%', '#,##0', 'yyyy-mm-dd', 'd/m/yy hh:mm', 'hh:mm:ss', '[h]:mm', 'h:mm AM/PM']
    for (let seed = 1; seed <= 400; seed++) {
      const random = randomFrom(seed * 7_919),
        book = emptyWorkbook('Data'),
        rows = 1 + random(6),
        columns = 1 + random(5),
        was: string[] = []
      const number = (): number =>
        pick(random, [
          () => random(100) - 50,
          () => 100 / 3,
          () => 200 / 3,
          () => (random(1_000_000) + 1) / 7,
          () => random(1_000_000) / 100,
          () => 46_000 + random(900),
          () => 46_000 + random(86_400) / 86_400,
          () => random(400_000) / 86_400,
          () => 1_234_567_890_123_456,
          () => 1e15,
          () => 1e21,
          () => 1.5e-7,
          () => -1 / 3e9,
          () => 1e300,
          () => 3e-307,
          () => 0.1 + 0.2,
          () => 60,
          () => 0,
        ])()
      const value = (): Scalar =>
        pick<() => Scalar>(random, [
          number,
          number,
          () => pick(random, letters),
          () => pick(random, letters),
          () => random(2) === 0,
          () => ({ error: '#DIV/0!' }),
        ])()
      for (let r = 1; r <= rows; r++)
        for (let c = 1; c <= columns; c++)
          if (random(5) > 0)
            put(book, `${String.fromCharCode(64 + c)}${r}`, {
              typed: value(),
              style: book.numberOfStyle({
                ...plainStyle(),
                numberFormat: Schema.decodeUnknownSync(UserText)(pick(random, formats)),
              }),
            })
      const again = twice(book)
      for (let r = 1; r <= rows; r++)
        for (let c = 1; c <= columns; c++) {
          const at = `${String.fromCharCode(64 + c)}${r}`,
            [before, after] = [valueAt(book, at), valueAt(again, at)],
            close =
              typeof before === 'number' &&
              typeof after === 'number' &&
              new NumberFormats().isDate(book.style(cellAt(book, at)?.style ?? 0).numberFormat) &&
              Math.abs(before - after) < 1 / 86_400
          if (!close)
            was.push(
              ...(JSON.stringify(before) === JSON.stringify(after)
                ? []
                : [`${at} ${JSON.stringify(before)} became ${JSON.stringify(after)}`]),
            )
        }
      expect(
        was,
        `${seed}: ${JSON.stringify(Result.getOrThrow(writeCsv(book, book.sheets[0]?.id ?? Schema.decodeUnknownSync(SheetId)('w_0'))))}`,
      ).toEqual([])
    }
  })
  it('T14 keeps numbers in quotes as numbers in the files of others', () => {
    expect(read('Rent,"1234.50"\r\nTax,"20"')).toEqual([
      ['Rent', 1234.5],
      ['Tax', 20],
    ])
    expect(read('\uFEFF"Item","Amount"\r\n"Rent","1234.50"\r\n"Tax","20"')).toEqual([
      ['Item', 'Amount'],
      ['Rent', 1234.5],
      ['Tax', 20],
    ])
    expect(read('\uFEFFItem,Amount\r\nRent,"1,234.50"\r\nTax,"20"')).toEqual([
      ['Item', 'Amount'],
      ['Rent', 1234.5],
      ['Tax', 20],
    ])
  })
  it('T14 keeps amounts in their columns when texts hold other separators', () => {
    const again = twice(readCsv(bytesOfText('sep=,\r\nBond|US|2028,100\r\nSwap|UK|2029,200\r\n'), 'Data'))
    expect([valueAt(again, 'A1'), valueAt(again, 'B1'), valueAt(again, 'B2')]).toEqual(['Bond|US|2028', 100, 200])
  })
  it('T14 keeps a percentage that is too small for a number as it was written', () => {
    expect(read('a,3E-308%,5E-324')).toEqual([['a', '3E-308%', '5E-324']])
  })
  it('T14 refuses a CSV whose filled cells lie too far apart [cap:SH-76]', () => {
    const book = emptyWorkbook('Data'),
      sheet = book.sheets[0]?.id ?? Schema.decodeUnknownSync(SheetId)('w_0'),
      message =
        'The filled cells of this sheet lie too far apart for a CSV. It would have 1000000 rows of 16384 fields. Move the far cells closer, or download the Excel file'
    put(book, 'XFD1000000', { typed: 1 })
    expect(writeCsv(book, sheet)).toEqual(Result.fail(new TooFarApart({ message })))
    expect(leaveAsCsv(book, sheet, 'csv')).toMatchObject({ refused: 'too_large', message })
  })
})
