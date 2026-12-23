import type { WorkbookReader } from '../model/workbook.ts'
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
export function binaryView(
  selected: boolean,
  height: number,
  width: number,
  { properties, layout }: { readonly properties: Uint8Array; readonly layout: Uint8Array },
) {
  return joinXls([
    binaryRecord(0x81),
    properties,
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
    layout,
    binaryRecord(0x91),
  ])
}
