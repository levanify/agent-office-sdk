import { Schema } from 'effect'
import { CellStyle, plainStyle, type Font, type Fill, type Borders } from '../model/style.ts'
import { builtInFormats } from './number-formats.data.ts'
import { joinXls, long, words } from './xls-binary.ts'
import type { Biff } from './xls-records.ts'
import {
  alignmentFlags,
  binaryAlignment,
  binaryBorder,
  binaryFill,
  binaryFont,
  borderBytes,
  fillBytes,
  fontBytes,
} from './xlsb-appearance.ts'
import { binaryRecord, binaryString } from './xlsb-output.ts'
import { binaryRecords, binaryText, invalidBinary } from './xlsb-records.ts'
const readCellStyle = Schema.decodeUnknownSync(CellStyle)

export function readBinaryStyles(data: Uint8Array | undefined, note: (message: string) => void) {
  const formats = new Map(builtInFormats),
    fonts: Font[] = [],
    fills: Fill[] = [],
    borders: Borders[] = [],
    cells: Biff[] = []
  let count: number | undefined
  if (data !== undefined)
    for (const { type, body } of binaryRecords(data, 0x116, 0x117)) {
      if (type === 0x2c) {
        const code = binaryText(body, 2)
        if (code.length > 255 || formats.size > 65535) invalidBinary('Invalid number format.')
        formats.set(body.word(0), code)
      } else if (type === 0x2b) fonts.push(binaryFont(body))
      else if (type === 0x2d) fills.push(binaryFill(body, note))
      else if (type === 0x2e) borders.push(binaryBorder(body))
      else if (type === 0x269) {
        if (count !== undefined || cells.length > 0) invalidBinary('Duplicate style table.')
        count = body.long(0)
        if (count > 65536) invalidBinary('Too many styles.')
      } else if (type === 0x2f && count !== undefined) {
        if (cells.length >= count || body.bytes.length !== 16) invalidBinary('Invalid cell style.')
        cells.push(body)
      } else if (type === 0x26a) {
        if (cells.length !== count) invalidBinary('Incomplete style table.')
        count = undefined
      }
      if (fonts.length > 65536 || fills.length > 65536 || borders.length > 65536)
        invalidBinary('Too many style components.')
    }
  if (count !== undefined) invalidBinary('Missing style table end.')
  const base = plainStyle()
  function component<T>(list: readonly T[], index: number, fallback: T) {
    if (list.length === 0 && index === 0) return fallback
    return list[index] ?? invalidBinary('Invalid cell style component.')
  }
  const styles = cells.map((xf) => {
    const numberFormat = formats.get(xf.word(2))
    if (numberFormat === undefined) note('Unknown number formats were replaced by General.')
    return readCellStyle({
      font: component(fonts, xf.word(4), base.font),
      fill: component(fills, xf.word(6), base.fill),
      borders: component(borders, xf.word(8), base.borders),
      alignment: binaryAlignment(xf),
      numberFormat: numberFormat ?? 'General',
      locked: (xf.word(12) & 4096) !== 0,
      hidden: (xf.word(12) & 8192) !== 0,
      ...((xf.word(12) & 32768) !== 0 ? { quoted: true } : {}),
    })
  })
  return styles.length === 0 ? [base] : styles
}
function section(id: number, items: readonly Uint8Array[]) {
  return joinXls([binaryRecord(id, long(items.length)), ...items, binaryRecord(id + 1)])
}
function catalogue<T>(make: (item: T) => Uint8Array) {
  const known = new Map<string, number>(),
    items: Uint8Array[] = []
  return {
    items,
    index: (item: T) => {
      const key = JSON.stringify(item)
      const previous = known.get(key)
      if (previous !== undefined) return previous
      const result = items.length
      items.push(make(item))
      known.set(key, result)
      return result
    },
  }
}
export function binaryStyles(styles: readonly CellStyle[]) {
  const codes = new Map([...builtInFormats].map(([id, name]) => [name, id]))
  const custom: Uint8Array[] = []
  const fonts = catalogue(fontBytes),
    fills = catalogue(fillBytes),
    borders = catalogue(borderBytes)
  const base = plainStyle()
  fonts.index(base.font)
  fills.index(base.fill)
  fills.index({ pattern: 'gray125' })
  borders.index(base.borders)
  const cells = styles.map((style) => {
    const format = style.numberFormat
    let index = codes.get(format)
    if (index === undefined) {
      index = 164 + custom.length
      codes.set(format, index)
      custom.push(binaryRecord(0x2c, words(index), binaryString(format)))
    }
    const bits =
      alignmentFlags(style.alignment) |
      (style.locked ? 4096 : 0) |
      (style.hidden ? 8192 : 0) |
      (style.quoted === true ? 32768 : 0)
    return binaryRecord(
      0x2f,
      words(0, index, fonts.index(style.font), fills.index(style.fill), borders.index(style.borders)),
      Uint8Array.of(style.alignment.turn, style.alignment.indent),
      words(bits, 63),
    )
  })
  return joinXls([
    binaryRecord(0x116),
    ...(custom.length === 0 ? [] : [section(0x267, custom)]),
    section(0x263, fonts.items),
    section(0x25b, fills.items),
    section(0x265, borders.items),
    section(0x272, [binaryRecord(0x2f, words(65535, 0, 0, 0, 0, 0, 0x1010, 0))]),
    section(0x269, cells),
    section(0x26b, [binaryRecord(0x30, long(0), words(1), Uint8Array.of(0, 255), binaryString('Normal'))]),
    binaryRecord(0x117),
  ])
}
