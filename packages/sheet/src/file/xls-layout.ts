import type { Sheet } from '../model/workbook.ts'
import { LegacyProtection } from './binary-protection.ts'
import { badXls } from './xls-container.ts'
import { LegacyLines } from './xls-dimensions.ts'
import { formulaRecords, records, type Biff } from './xls-records.ts'

interface Bounds {
  readonly firstRow: number
  readonly lastRow: number
  readonly firstColumn: number
  readonly lastColumn: number
}
export type Shared =
  | (Bounds & { readonly kind: 'shared'; readonly tokens: Uint8Array })
  | (Bounds & { readonly kind: 'array'; readonly tokens: Uint8Array; readonly tail: Uint8Array })
  | (Bounds & { readonly kind: 'table'; readonly body: Biff })
export type SharedAt = (body: Biff, row: number, column: number) => Shared | undefined
const mostGroups = 65536
const inside = (group: Bounds, row: number, column: number): boolean =>
  row >= group.firstRow && row <= group.lastRow && column >= group.firstColumn && column <= group.lastColumn
function groupIn(type: number, body: Biff): Shared {
  const bounds = {
    firstRow: body.word(0),
    lastRow: body.word(2),
    firstColumn: body.byte(4),
    lastColumn: body.byte(5),
  }
  if (type === 0x236) {
    if (body.bytes.length < 16) badXls('Invalid data table.')
    return { ...bounds, kind: 'table', body }
  }
  const start = type === 0x4bc ? 10 : 14,
    end = start + body.word(start - 2)
  if (end === start || end > body.bytes.length || (type === 0x4bc && end !== body.bytes.length))
    badXls('Invalid shared formula definition.')
  const tokens = body.bytes.subarray(start, end)
  return type === 0x4bc
    ? { ...bounds, kind: 'shared', tokens }
    : { ...bounds, kind: 'array', tokens, tail: body.bytes.subarray(end) }
}
export type StyleAt = (index: number, isForLines?: boolean) => number
export function worksheetLayout(
  data: Biff,
  start: number,
  limit: number | undefined,
  sheet: Sheet,
  { note, styleAt }: { readonly note: (text: string) => void; readonly styleAt: StyleAt },
): SharedAt {
  const groups = new Map<number, Shared>(),
    lines = new LegacyLines(sheet, note, (index) => styleAt(index, true)),
    protection = new LegacyProtection()
  let anchor: Biff | undefined
  for (const { type, body } of records(data, start, 16, limit)) {
    if (type === 0x4bc || type === 0x221 || type === 0x236) {
      if (anchor === undefined || anchor.word(20) !== 5 || ![1, 2].includes(anchor.byte(22)))
        badXls('Missing shared formula anchor.')
      const row = anchor.word(0),
        column = anchor.word(2),
        key = row * 256 + column,
        group = groupIn(type, body)
      if (
        groups.has(key) ||
        groups.size >= mostGroups ||
        !inside(group, row, column) ||
        anchor.word(23) !== row ||
        anchor.word(25) !== column
      )
        badXls('Invalid shared formula definition.')
      groups.set(key, group)
    } else {
      lines.take(type, body)
      protection.take(type, body)
    }
    anchor = formulaRecords.has(type) ? body : undefined
  }
  lines.finish()
  if (protection.sheet !== null) sheet.putPart('protection', protection.sheet)
  return (body, row, column) => {
    if (body.byte(22) > 2 || body.byte(22) === 0 || body.word(20) !== 5) return undefined
    const anchorColumn = body.word(25)
    if (anchorColumn >= 256) badXls('Invalid anchor column.')
    const group = groups.get(body.word(23) * 256 + anchorColumn)
    if (group === undefined) return undefined
    if (!inside(group, row, column)) badXls('Shared formula outside its declared group.')
    return group
  }
}
export const isAnchor = (body: Biff, row: number, column: number): boolean =>
  body.word(23) === row && body.word(25) === column
