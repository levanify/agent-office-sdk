import type { WorkbookReader } from '../model/workbook.ts'
import { builtInFormats } from './number-formats.data.ts'
import { joinXls, long, numberBytes, unicode, words } from './xls-binary.ts'

function field(value: number) {
  const out: number[] = []
  while (value >= 128) {
    out.push(128 | (value & 127))
    value >>>= 7
  }
  return Uint8Array.of(...out, value)
}
export function binaryRecord(id: number, ...parts: readonly Uint8Array[]) {
  const length = parts.reduce((n, p) => n + p.length, 0)
  return joinXls([field(id), field(length), ...parts])
}
export const binaryString = (text: string) => joinXls([long(text.length), unicode(text)])
function section(id: number, items: readonly Uint8Array[]) {
  return joinXls([binaryRecord(id, long(items.length)), ...items, binaryRecord(id + 1)])
}
export function binaryStyles(formats: readonly string[]) {
  const codes = new Map([...builtInFormats].map(([id, name]) => [name, id]))
  const custom: Uint8Array[] = []
  const xf = (parent: number, format: number) =>
    binaryRecord(0x2f, words(parent, format, 0, 0, 0, 0, 0x1010, format === 0 ? 0 : 1))
  const cells = formats.map((format) => {
    let index = codes.get(format)
    if (index === undefined) {
      index = 164 + custom.length
      custom.push(binaryRecord(0x2c, words(index), binaryString(format)))
    }
    return xf(0, index)
  })
  const font = binaryRecord(
    0x2b,
    words(220, 0, 400, 0),
    Uint8Array.of(0, 2, 0, 0),
    new Uint8Array(8),
    Uint8Array.of(0),
    binaryString('Calibri'),
  )
  const fill = (pattern: number) => binaryRecord(0x2d, long(pattern), new Uint8Array(64))
  const border = binaryRecord(0x2e, new Uint8Array(51))
  return joinXls([
    binaryRecord(0x116),
    ...(custom.length === 0 ? [] : [section(0x267, custom)]),
    section(0x263, [font]),
    section(0x25b, [fill(0), fill(17)]),
    section(0x265, [border]),
    section(0x272, [xf(65535, 0)]),
    section(0x269, cells),
    section(0x26b, [binaryRecord(0x30, long(0), words(1), Uint8Array.of(0, 255), binaryString('Normal'))]),
    binaryRecord(0x117),
  ])
}
export function binaryBook(
  tabs: readonly Uint8Array[],
  settings: WorkbookReader['calculation'],
  names: readonly Uint8Array[],
) {
  const slot = (index: number) => joinXls([long(0), long(index), long(index)])
  const mode = settings.mode === 'manual' ? 0 : settings.mode === 'autoNoTable' ? 2 : 1
  const flags = 2 | (settings.loops ? 4 : 0) | (settings.precisionAsShown ? 0 : 8) | 32 | 64
  return joinXls([
    binaryRecord(0x83),
    binaryRecord(0x99, long(Number(settings.date1904)), long(0), binaryString('')),
    binaryRecord(0x87),
    binaryRecord(0x9e, long(0), long(0), long(18000), long(12000), long(600), long(0), long(0), Uint8Array.of(120)),
    binaryRecord(0x88),
    binaryRecord(0x8f),
    ...tabs,
    binaryRecord(0x90),
    binaryRecord(0x161),
    binaryRecord(0x165),
    binaryRecord(0x16a, long(tabs.length), ...tabs.map((_, i) => slot(i))),
    binaryRecord(0x162),
    ...names,
    binaryRecord(
      0x9d,
      long(settings.legacyCalcId ?? 0),
      long(mode),
      long(settings.loopCount),
      numberBytes(settings.loopChange),
      long(1),
      words(flags),
    ),
    binaryRecord(0x84),
  ])
}
export function binaryView(selected: boolean, height: number, width: number) {
  return joinXls([
    binaryRecord(0x81),
    binaryRecord(0x94, long(0), long(height), long(0), long(width)),
    binaryRecord(0x85),
    binaryRecord(
      0x89,
      words(selected ? 0x3dc : 0x39c),
      long(0),
      long(0),
      long(0),
      long(64),
      words(100, 0, 0, 0),
      long(0),
    ),
    binaryRecord(0x8a),
    binaryRecord(0x86),
    binaryRecord(0x1e5, long(0xffffffff), words(8, 300, 0, 0)),
    binaryRecord(0x91),
  ])
}
