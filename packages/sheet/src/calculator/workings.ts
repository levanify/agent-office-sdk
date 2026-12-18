import { shownValue, type Formula } from '../model/cell.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { boxIn } from '../model/boxes.ts'
import { agree, sameScalar } from './agreeing.ts'
import type { CellNode } from './cell-node.ts'
import { Cells, load, type ColumnReading } from './cells.ts'
import { Desktop } from './desktop.ts'
import type { Evaluation } from './evaluation.ts'
import { programText } from './programs.ts'
import { Reads } from './reads.ts'
import { Ripple } from './ripple.ts'
import { Spills } from './spills.ts'

export class Workings {
  readonly cells: Cells
  readonly desk: Desktop
  readonly reads: Reads
  readonly spills: Spills
  readonly ripple: Ripple
  readonly #evaluation: Evaluation
  readonly #orphans: readonly CellNode[]
  constructor(book: WorkbookReader, evaluation: Evaluation, readsColumns?: ColumnReading, desk?: Desktop) {
    this.cells = new Cells(book, readsColumns)
    this.desk = desk ?? new Desktop(book, evaluation, this.cells)
    if (desk !== undefined) desk.sitWith(this.cells)
    this.reads = new Reads(this.cells, this.desk, evaluation)
    this.spills = new Spills(this.cells, evaluation)
    this.ripple = new Ripple(this.cells)
    this.#evaluation = evaluation
    evaluation.forget()
    evaluation.sitAt(this.desk, this.reads)
    this.#orphans = this.#connect()
  }
  get orphans(): readonly CellNode[] { return this.#orphans }
  get calculating(): readonly CellNode[] { return this.cells.all.filter((n) => n.calculates) }
  #connect(): readonly CellNode[] {
    const nodes = [...this.cells.all], followers = new Map<CellNode, CellNode[]>(), orphans: CellNode[] = []
    for (const node of nodes) {
      const cell = this.cells.cellOf(node)
      if (cell?.formula !== undefined) this.#link(node, cell.formula)
      if (node.kind !== 'shown') continue
      const from = cell?.spilledFrom, owner = from === undefined ? undefined : this.cells.keyed(node.at.sheetId, from.row, from.column, false)
      if (owner === undefined || owner.kind !== 'block' && owner.kind !== 'spilling' && owner.kind !== 'data table' || this.#leftOver(node, owner)) { node.kind = 'typed'; node.value = null; node.state = 'none'; orphans.push(node); continue }
      node.owner = owner
      owner.addUser(node)
      if (owner.kind === 'data table') { node.kind = 'data table'; continue }
      const all = followers.get(owner)
      if (all === undefined) followers.set(owner, [node]); else all.push(node)
    }
    for (const [owner, all] of followers) this.spills.adopt(owner, all)
    return orphans
  }
  #leftOver(node: CellNode, owner: CellNode): boolean {
    const area = owner.kind === 'spilling' ? undefined : this.cells.cellOf(owner)?.formula?.area, sheet = this.cells.sheet(node.at.sheet), box = area === undefined || sheet === undefined ? undefined : boxIn(sheet, area)
    return box !== undefined && (node.at.row < box.fromRow || node.at.row > box.toRow || node.at.column < box.fromColumn || node.at.column > box.toColumn)
  }
  #link(node: CellNode, formula: Formula): void {
    node.program = this.desk.programs.program(formula, node)
    if (node.kind === 'data table') for (const range of this.reads.tableEdges(node)) this.cells.watched(range.sheet)?.watch(range).add(node)
  }
  replace(node: CellNode): { readonly changed: boolean; readonly freed: readonly CellNode[] } {
    const cell = this.cells.cellOf(node), { program, kind, value, state, owner } = node, formula = cell?.formula
    const same = program !== undefined && formula !== undefined && program.text === programText(formula), follows = owner !== undefined && cell?.spilledFrom !== undefined
    if (same || follows) {
      if (state === (cell?.result?.state ?? 'none') && agree(value, shownValue(cell))) return { changed: false, freed: [] }
      load(node, cell)
      node.kind = kind
      return { changed: true, freed: [] }
    }
    if (program !== undefined) this.desk.programs.unlink(program, node)
    owner?.dropUser(node)
    node.owner = undefined
    node.program = undefined
    this.#evaluation.drop(node)
    this.desk.forgetCell(node)
    const freed = this.spills.drop(node)
    load(node, cell)
    if (cell?.spilledFrom !== undefined) { node.kind = 'typed'; node.value = null; node.state = 'none' }
    if (formula !== undefined) this.#link(node, formula)
    return { changed: program !== undefined || formula !== undefined || owner !== undefined || !sameScalar(value, node.value), freed }
  }
}
