import { listOf } from '@office/core'
import { Schema } from 'effect'
import { boxIn, minus } from '../model/boxes.ts'
import type { Box } from '../model/address.ts'
import { SheetArea } from '../model/cell.ts'
import type { SheetReader } from '../model/workbook.ts'

export const MayGo = Schema.Union([Schema.Boolean, listOf(SheetArea)])
export type MayGo = typeof MayGo.Type
export function mustStay(sheet: SheetReader, written: readonly Box[], may: MayGo): readonly Box[] {
  if (may === true) return []
  const cited = may === false ? [] : may.flatMap((m) => (m.sheet === sheet.id ? (boxIn(sheet, m.area) ?? []) : []))
  return cited.reduce<readonly Box[]>((left, box) => left.flatMap((b) => minus(b, box)), written)
}
