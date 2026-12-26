import type { Calculation } from '../model/workbook.ts'
import type { CellNode } from './cell-node.ts'
import type { Evaluation } from './evaluation.ts'
import type { ChangedCell, RustCells } from './rust-cells.ts'
import { RustChange } from './rust-change.ts'
import type { Workings } from './workings.ts'

export interface Edited {
  readonly changed: readonly ChangedCell[]
  readonly worked: number
  readonly written: readonly CellNode[]
  readonly tables: ReadonlySet<CellNode>
}
export interface NotEdited {
  readonly left: readonly CellNode[]
}
export function editedByRust(
  rust: RustCells,
  workings: Workings,
  evaluation: Evaluation,
  seeds: ReadonlySet<CellNode>,
  settings: Calculation,
): Edited | NotEdited {
  const change = new RustChange(rust, workings, evaluation),
    touched: CellNode[] = []
  for (const seed of seeds) {
    const table = seed.kind === 'data table' ? (seed.owner ?? seed) : undefined
    if (table !== undefined) change.tables.add(table)
    else if (seed.kind === 'shown') return { left: [] }
    else touched.push(seed)
  }
  for (const seed of touched) if (!seed.calculates) rust.putAwake(seed)
  change.begin(settings)
  for (const seed of touched) rust.touch(seed)
  if (!change.works()) {
    change.undo()
    return { left: change.left }
  }
  change.keep()
  for (const seed of touched) {
    if (!seed.calculates || seed.state !== 'none') continue
    seed.value = rust.peek(seed.sheet, seed.row, seed.column)
    seed.state = 'calculated'
  }
  const { changed } = rust
  return { changed, worked: rust.endChange(true), written: change.written, tables: change.tables }
}
