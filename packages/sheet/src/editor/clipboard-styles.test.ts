import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { plainStyle, CellStyle } from '../model/style.ts'
import { changeOfCss, cssOfStyle, hexOf } from './clipboard-styles.ts'

const read = (css: string): ReadonlyMap<string, string> =>
  new Map(
    css
      .split(';')
      .filter((part) => part !== '')
      .map((part) => {
        const at = part.indexOf(':')
        return [part.slice(0, at).trim(), part.slice(at + 1).trim()]
      }),
  )
it('S19 carries the look of a cell to another program and back', () => {
  const plain = plainStyle(),
    style = Schema.decodeUnknownSync(CellStyle)({
      ...plain,
      font: { ...plain.font, bold: true, italic: true, strike: true, underline: 'single', size: 14 },
      alignment: { ...plain.alignment, across: 'center', down: 'top' },
      borders: { ...plain.borders, top: { kind: 'thin' }, bottom: { kind: 'double' } },
    })
  expect(changeOfCss(read(cssOfStyle(style, () => undefined)))).toEqual({
    font: { name: 'Calibri', size: 14, bold: true, italic: true, underline: 'single', strike: true },
    alignment: { across: 'centre', down: 'top' },
    borders: { top: { kind: 'thin', colour: '#000000' }, bottom: { kind: 'double', colour: '#000000' } },
  })
})
it('S19 reads the colours and number formats that Excel puts on the clipboard', () => {
  expect(['#1f3a5f', '#abc', 'rgb(31, 58, 95)', 'red', 'windowtext', undefined].map(hexOf)).toEqual([
    '#1F3A5F',
    '#AABBCC',
    '#1F3A5F',
    '#FF0000',
    '#000000',
    undefined,
  ])
  expect(changeOfCss(read('background-color:#FFFF00;color:black;mso-number-format:0%'))).toEqual({
    fill: '#FFFF00',
    numberFormat: '0%',
  })
})
