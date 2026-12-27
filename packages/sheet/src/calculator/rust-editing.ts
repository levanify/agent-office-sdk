import type { Calculation } from '../model/workbook.ts'
import type { CellNode } from './cell-node.ts'
import type { Evaluation } from './evaluation.ts'
import type { ChangedCell } from './rust-answers.ts'
import type { RustCells } from './rust-cells.ts'
import { RustChange } from './rust-change.ts'
import type { Workings } from './workings.ts'

export interface Edited {
  readonly changed: readonly ChangedCell[]
  readonly worked: number
  readonly written: readonly CellNode[]
  readonly afterwards: ReadonlySet<CellNode>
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
    touched: CellNode[] = [],
    resting: CellNode[] = []
  for (const seed of seeds) {
    const table = seed.kind === 'data table' ? (seed.owner ?? seed) : undefined
    if (table !== undefined) change.tables.add(table)
    else if (seed.kind === 'shown') return { left: carried(rust, workings) }
    else if (seed.calculates && seed.relies) resting.push(seed)
    else touched.push(seed)
  }
  for (const seed of [...touched.filter((node) => !node.calculates), ...resting]) rust.putAwake(seed)
  const was = touched.map(({ value, state }) => ({ value, state }))
  change.begin(settings)
  for (const seed of touched) rust.touch(seed)
  rust.later.takeUpCarried()
  if (!change.works()) {
    change.undo(true, seeds)
    for (const [i, seed] of touched.entries()) {
      seed.value = was[i]?.value ?? null
      seed.state = was[i]?.state ?? 'none'
    }
    return { left: [...change.left, ...carried(rust, workings)] }
  }
  change.keep()
  for (const seed of touched) {
    if (!seed.calculates || (seed.usable && seed.state !== 'none')) continue
    seed.value = rust.peek(seed.sheet, seed.row, seed.column)
    seed.state = 'calculated'
  }
  const { changed } = rust
  return {
    changed,
    worked: rust.endChange(true),
    written: change.written,
    afterwards: new Set([...change.tables, ...resting]),
  }
}
function carried(rust: RustCells, { cells }: Workings): readonly CellNode[] {
  const all = cells.wakeAll(rust.carried)
  for (const node of all) {
    node.state = cells.cellOf(node)?.result?.state ?? 'none'
    node.relies &&= node.value !== null
  }
  rust.later.dropCarried()
  return all
}
