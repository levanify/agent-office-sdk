import { Schema } from 'effect'
import type { FormulaPart, Reference } from '../model/cell.ts'
import { SheetId, columnKey, rowKey } from '../model/ids.ts'

const shapes = ['cell', 'range', 'rows', 'columns'] as const,
  mark = '`'
const number = (text: string | undefined): number => Number.parseInt(text ?? '', 36)

export function writeStored(parts: readonly FormulaPart[]): string {
  return parts
    .map((p) => (typeof p === 'string' ? p.replaceAll(mark, mark + mark) : mark + writeKeys(p) + mark))
    .join('')
}
function writeKeys({ sheet, lastSheet, shape, area, fixed }: Reference): string {
  const flags = [fixed.fromRow, fixed.fromColumn, fixed.toRow, fixed.toColumn].map((f) => (f ? '1' : '0')).join('')
  return [
    `${shapes.indexOf(shape)}${flags}`,
    ...[area.fromRow, area.fromColumn, area.toRow, area.toColumn].map((k) => k.toString(36)),
    ...(sheet === undefined ? [] : [sheet]),
    ...(lastSheet === undefined ? [] : [lastSheet]),
  ].join('.')
}
function readKeys(text: string): Reference {
  const [about = '', a, b, c, d, sheet, last] = text.split('.'),
    flag = (at: number): boolean => about[at] === '1'
  return {
    sheet: sheet === undefined ? undefined : Schema.decodeUnknownSync(SheetId)(sheet),
    lastSheet: last === undefined ? undefined : Schema.decodeUnknownSync(SheetId)(last),
    shape: shapes[Number(about[0])] ?? 'cell',
    area: {
      fromRow: rowKey(number(a)),
      fromColumn: columnKey(number(b)),
      toRow: rowKey(number(c)),
      toColumn: columnKey(number(d)),
    },
    fixed: { fromRow: flag(1), fromColumn: flag(2), toRow: flag(3), toColumn: flag(4) },
  }
}
export function readStored(text: string): readonly FormulaPart[] {
  const parts: FormulaPart[] = []
  let plain = '',
    at = 0
  while (at < text.length) {
    const next = text.indexOf(mark, at)
    if (next < 0) {
      plain += text.slice(at)
      break
    }
    plain += text.slice(at, next)
    if (text[next + 1] === mark) {
      plain += mark
      at = next + 2
      continue
    }
    const end = text.indexOf(mark, next + 1)
    if (plain !== '') parts.push(plain)
    plain = ''
    parts.push(readKeys(text.slice(next + 1, end)))
    at = end + 1
  }
  if (plain !== '') parts.push(plain)
  return parts
}
