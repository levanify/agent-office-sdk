import { describe, expect, it } from 'vitest'
import { UserText } from '@office/core'
import { bytesOfText } from '@office/ooxml'
import type { Scalar } from '../model/cell.ts'
import { plainStyle } from '../model/style.ts'
import { readCsv, writeCsv } from './csv.ts'
import { emptyWorkbook } from './empty-workbook.ts'
import { cellAt, put, valueAt } from './made-file.ts'

const read = (text: string | Uint8Array): readonly (readonly Scalar[])[] => {
  const book = readCsv(typeof text === 'string' ? bytesOfText(text) : text, 'Data'), used = book.sheets[0]?.used ?? { rows: 0, columns: 0 }
  return Array.from({ length: used.rows }, (_, r) => Array.from({ length: used.columns }, (_unused, c) => valueAt(book, `${String.fromCharCode(65 + c)}${r + 1}`)))
}
const wide = (text: string, big: boolean): number[] => Array.from({ length: text.length }, (_, i) => text.charCodeAt(i)).flatMap((n) => (big ? [n >> 8, n & 255] : [n & 255, n >> 8]))

describe('a file with separated values', () => {
  it('T14 reads quotes, line breaks and empty fields', () => { expect(read('a,"b ""c"" d","x\r\ny"\r\n,,\r\n"1,5",,z')).toEqual([['a', 'b "c" d', 'x\r\ny'], [null, null, null], ['1,5', null, 'z']].map((r, i) => (i === 2 ? ['1,5', null, 'z'] : r))) })
  it('T14 finds the separator, also when the file names it', () => {
    expect(read('a;b;c\n1;2,5;3')).toEqual([['a', 'b', 'c'], [1, 2.5, 3]])
    expect(read('a\tb\n1\t2')).toEqual([['a', 'b'], [1, 2]])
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
    expect(read('1,-2.5,007,+65 123,1234567890123456,2E10,1.5E+3,12%,TRUE,#N/A,(5)')).toEqual([[1, -2.5, '007', '+65 123', '1234567890123456', '2E10', 1500, 0.12, true, { error: '#N/A' }, '(5)']])
    expect(read('a,"1,234"')).toEqual([['a', '1,234']])
    expect(read('a,"1,234",2.5')).toEqual([['a', 1234, 2.5]])
    expect(read('a;1.234;2,5')).toEqual([['a', 1234, 2.5]])
    expect(read('a;1.234')).toEqual([['a', '1.234']])
  })
  it('T14 takes only dates that can mean one day', () => {
    expect(read('2026-12-19,2026-02-30,03/04/2026,1900-01-01,2026-12-19 06:00')).toEqual([[46_375, '2026-02-30', '03/04/2026', 1, 46_375.25]])
    const book = readCsv(bytesOfText('2026-12-19'), 'Data')
    expect(book.style(cellAt(book, 'A1')?.style ?? 0).numberFormat).toBe('yyyy-mm-dd')
  })
  it('T14 never makes a formula, and guards text that looks like one', () => {
    expect(read('=1+1,@x,-a')).toEqual([['=1+1', '@x', '-a']])
    const book = emptyWorkbook('Data'), texts = ['=HYPERLINK("x")', '+1', '-a', '@x', '\tx', "'=a", "'plain", 'a,b']
    texts.forEach((typed, i) => { put(book, `A${i + 1}`, { typed }) })
    put(book, 'B1', { typed: -5 })
    const sheet = book.sheets[0]?.id
    if (sheet === undefined) throw new Error('It has a sheet')
    const csv = writeCsv(book, sheet), lines = csv.split('\r\n')
    expect(lines[0]).toBe(`"'=HYPERLINK(""x"")",-5`)
    expect(lines.slice(1, 4)).toEqual(["'+1,", "'-a,", "'@x,"])
    expect(read(csv).map((r) => r[0])).toEqual(texts)
  })
  it('T14 writes dates so that everybody reads the same day, and numbers in full', () => {
    const book = emptyWorkbook('Data'), date = book.numberOfStyle({ ...plainStyle(), numberFormat: UserText.parse('d/m/yy') }), rounded = book.numberOfStyle({ ...plainStyle(), numberFormat: UserText.parse('0.0') }), hours = book.numberOfStyle({ ...plainStyle(), numberFormat: UserText.parse('[h]:mm') })
    put(book, 'A1', { typed: 46_375, style: date })
    put(book, 'B1', { typed: 46_375.25, style: date })
    put(book, 'C1', { typed: 1.23456, style: rounded })
    put(book, 'D1', { typed: 1.5, style: hours })
    put(book, 'E1', { typed: -3, style: date })
    const sheet = book.sheets[0]?.id
    expect(sheet === undefined ? '' : writeCsv(book, sheet)).toBe('2026-12-19,2026-12-19 06:00:00,1.23456,36:00,-3\r\n')
  })
  it('T14 reads small percentages, and keeps what is too large or too small for a number as text', () => {
    expect(read('0.0000001%,0.07%,12%,1.5E-9%')).toEqual([[1e-9, 0.0007, 0.12, 1.5e-11]])
    expect(read('1E+310,-1E+310,1E+310%,1E-400,0E+10')).toEqual([['1E+310', '-1E+310', '1E+310%', '1E-400', 0]])
  })
  it('T14 keeps the difference between an empty text and an empty cell, there and back', () => {
    for (const text of ['a,"",c\r\n', 'a,""\r\n', '""\r\n', 'a,""\r\nb,\r\n', 'a,,c\r\n']) { const book = readCsv(bytesOfText(text), 'Data'), [sheet] = book.sheets; expect(sheet === undefined ? '' : writeCsv(book, sheet.id)).toBe(text) }
  })
})
