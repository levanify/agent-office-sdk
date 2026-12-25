import type { Box } from '../model/address.ts'
import { boxesCrossing, boxIn, cellsIn, contains, crosses, everyCell } from '../model/boxes.ts'
import { blockFormulasIn } from '../model/fixed-blocks.ts'
import { tableBoxes } from '../model/table-area.ts'
import type { SheetReader } from '../model/workbook.ts'
import type { Write } from './writes.ts'
import { nameOf, type WhyNot } from './writing.ts'

export interface Held {
  readonly kind: 'table' | 'merge' | 'array' | 'data_table' | 'spill' | 'filter'
  readonly box: Box
  readonly name?: string
}
const called: Readonly<Record<Held['kind'], string>> = {
  table: 'The table',
  merge: 'The merged cell',
  array: 'The array formula',
  data_table: 'The sensitivity table',
  spill: 'The formula that fills several cells,',
  filter: 'The filter',
}

export function heldOn(sheet: SheetReader, near: Box = everyCell): readonly Held[] {
  const held: Held[] = tableBoxes(sheet).map(({ table, box }) => ({ kind: 'table', box, name: table.name })),
    { merges, filter } = sheet.parts
  for (const box of boxesCrossing(sheet, merges, near)) held.push({ kind: 'merge', box })
  const filtered = filter === null ? undefined : boxIn(sheet, filter.area)
  if (filtered !== undefined) held.push({ kind: 'filter', box: filtered })
  for (const { row, column, kind, area } of sheet.blockFormulas?.() ?? blockFormulasIn(sheet)) {
    const box = boxIn(sheet, area ?? { fromRow: row, toRow: row, fromColumn: column, toColumn: column })
    if (box !== undefined) held.push({ kind: kind === 'dynamic' ? 'spill' : kind, box })
  }
  return held
}
export const overwritten = (held: readonly Held[], target: Box): readonly Held[] =>
  held.filter((h) => h.kind === 'table' || h.kind === 'filter' || !contains(target, h.box))
const alone = (h: Held): boolean => (h.kind === 'array' || h.kind === 'spill') && cellsIn(h.box) === 1
const clash = (a: Held, b: Held): boolean =>
  crosses(a.box, b.box) &&
  !((a.kind === 'table' && alone(b)) || (b.kind === 'table' && alone(a))) &&
  (a.kind === 'table' ||
    b.kind === 'table' ||
    (a.kind === 'merge' && b.kind !== 'filter') ||
    (b.kind === 'merge' && a.kind !== 'filter'))
export const besideTable = (sheet: SheetReader, name: string): readonly Held[] =>
  heldOn(sheet).filter((h) => h.name?.toLowerCase() !== name.toLowerCase())
export const fitsApart = (one: Held, staying: readonly Held[]): boolean => !staying.some((s) => clash(one, s))
export function whyTogether(
  sheet: SheetReader,
  coming: readonly Held[],
  staying: readonly Held[],
): WhyNot<'in_the_way'> | undefined {
  for (const one of coming) {
    const other = staying.find((s) => clash(one, s))
    if (other !== undefined)
      return {
        reason: 'in_the_way',
        message: `${called[other.kind]} ${other.name ?? `in ${nameOf(sheet, other.box)}`} is in the way. ${one.kind === 'table' ? 'A table' : one.kind === 'merge' ? 'Merged cells' : called[one.kind]} cannot overlap it`,
      }
  }
  return undefined
}
export function whyNoRoom(
  sheet: SheetReader,
  writes: readonly Pick<Write, 'content'>[],
  merges: readonly Box[],
  staying: () => readonly Held[],
): WhyNot<'in_the_way'> | undefined {
  const arrays = writes.flatMap(({ content }) => {
    const area = content.formula?.kind === 'array' ? content.formula.area : undefined,
      box = area === undefined ? undefined : boxIn(sheet, area)
    return box === undefined || cellsIn(box) === 1 ? [] : [{ kind: 'array' as const, box }]
  })
  return merges.length === 0 && arrays.length === 0
    ? undefined
    : whyTogether(sheet, [...merges.map((box) => ({ kind: 'merge' as const, box })), ...arrays], staying())
}
