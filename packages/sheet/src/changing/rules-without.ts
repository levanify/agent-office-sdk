import type { Box } from '../model/address.ts'
import { areaIn, boxIn, crosses, minus } from '../model/boxes.ts'
import type { Area } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import { each, rebased, type Kept } from './follow-parts.ts'
import type { Recording } from './recording.ts'

export function rulesWithout<T extends { readonly areas: readonly Area[] }>(to: Recording, id: SheetId, rules: readonly T[], hole: Box, rewrite: (rule: T, kept: Kept) => T): readonly T[] {
  const sheet = to.sheet(id)
  return each(rules, (rule) => {
    const boxes = rule.areas.flatMap((a) => boxIn(sheet, a) ?? [])
    if (!boxes.some((box) => crosses(box, hole))) return rule
    const left = boxes.flatMap((box) => minus(box, hole)), [was] = boxes, [now] = left
    if (was === undefined || now === undefined) return undefined
    const by = { rows: now.fromRow - was.fromRow, columns: now.fromColumn - was.fromColumn }
    return { ...rewrite(rule, (f) => (f === undefined ? undefined : rebased(f, by, to.book, sheet))), areas: left.flatMap((box) => areaIn(sheet, box) ?? []) }
  })
}
