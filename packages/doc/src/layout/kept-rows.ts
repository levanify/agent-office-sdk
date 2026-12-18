import type { Element } from '@office/ooxml'
import { child } from '@office/ooxml'
import type { Formatting } from '../model/formatting.ts'
import type { BlockId } from '../model/ids.ts'
import type { ListLabel } from '../model/numbering.ts'
import type { StyleLayers } from '../model/style-sheet.ts'
import type { Seat } from '../model/table-grid.ts'
import { switchOf } from '../model/tree.ts'
import type { LayoutRules, LayoutWork } from './layout-work.ts'
import type { PlacedStrip, RowStrip, TableRun } from './strips.ts'
import type { CellLook } from './table-look.ts'

export interface LaidCell { readonly seat: Seat; readonly look: CellLook; readonly deep: number; readonly placed: readonly PlacedStrip[]; readonly height: number }
export interface KnownTable {
  readonly rows: readonly (Element | undefined)[]
  readonly how: string
  readonly laid: readonly ReadonlyMap<number, LaidCell>[]
  readonly heights: readonly number[]
  readonly strips: readonly RowStrip[]
  readonly run: TableRun
  readonly formatting: Formatting
  readonly labels: ReadonlyMap<BlockId, ListLabel>
  readonly rules: LayoutRules
  readonly inside: StyleLayers
  readonly on: string | undefined
  readonly path: string
  readonly grid: number | undefined
  readonly noteShown: string
}
interface Rows { readonly rows: readonly Element[]; readonly seats: readonly (readonly Seat[])[]; readonly how: string }
export interface RowsToLay { readonly again: ReadonlySet<number>; readonly kept: KnownTable | undefined }

export function rowsToLay({ rows, seats, how }: Rows, known: KnownTable | undefined, { doc, rules, inside, on, path, grid, noteShown, typed }: LayoutWork): RowsToLay {
  const everything: RowsToLay = { again: new Set(rows.keys()), kept: undefined }
  if (known === undefined || known.how !== how || known.rows.length !== rows.length || known.formatting !== doc.formatting || known.labels !== doc.labels || known.rules !== rules || known.inside !== inside || known.on !== on || known.path !== path || known.grid !== grid || known.noteShown !== noteShown) return everything
  const again = new Set<number>(), joined = (r: number): boolean => seats[r]?.some((s) => s.merge === 'goes-on') === true
  for (const [r, row] of rows.entries()) {
    const { fields, notes, objects } = doc.holds(row)
    if (known.rows[r] === row && !fields && !notes && !objects && (typed === undefined || !doc.paragraphsOf(row).includes(typed.from))) continue
    let from = r, to = r
    while (from > 0 && joined(from)) from--
    while (joined(to + 1)) to++
    again.add(r)
    for (let i = from; i <= to; i++) again.add(i)
    if (to + 1 < rows.length) { again.add(to + 1); for (let i = to + 2; joined(i); i++) again.add(i) }
  }
  const { headers } = known.run, marked = (r: number): boolean => switchOf(child(rows[r], 'w:trPr'), 'w:tblHeader') === true
  return [...again].some((r) => r < headers.length || (r === headers.length && marked(r))) ? everything : { again, kept: known }
}
