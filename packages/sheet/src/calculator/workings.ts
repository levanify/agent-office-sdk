import { shownValue } from '../model/cell.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import type { BesideCells } from '../model/beside-cells.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { boxIn } from '../model/boxes.ts'
import { agree, sameScalar } from './agreeing.ts'
import type { CellNode } from './cell-node.ts'
import { Cells, load, type LineReading } from './cells.ts'
import { Desktop } from './desktop.ts'
import type { Evaluation } from './evaluation.ts'
import { Reads } from './reads.ts'
import { Ripple } from './ripple.ts'
import { Spills } from './spills.ts'
import { Standing } from './standing.ts'

export class Workings {
  readonly cells: Cells
  readonly desk: Desktop
  readonly reads: Reads
  readonly standing: Standing
  readonly spills: Spills
  readonly ripple: Ripple
  readonly #evaluation: Evaluation
  readonly #orphans: readonly CellNode[]
  constructor(book: Workbook, evaluation: Evaluation, readsLines?: LineReading, desk?: Desktop) {
    desk?.leave()
    const cells = new Cells(book, readsLines)
    this.cells = cells
    book.closesWith(() => {
      cells.close()
    })
    this.desk = desk ?? new Desktop(book, evaluation, this.cells)
    if (desk !== undefined) desk.sitWith(this.cells)
    this.ripple = new Ripple(this.cells)
    this.standing = new Standing(this.cells, this.ripple)
    this.reads = new Reads(this.cells, this.desk, evaluation, this.standing)
    this.spills = new Spills(this.cells, evaluation)
    this.#evaluation = evaluation
    evaluation.forget()
    evaluation.sitAt(this.desk, this.reads, this.ripple)
    this.#orphans = this.#connect()
  }
  get orphans(): readonly CellNode[] {
    return this.#orphans
  }
  get calculating(): readonly CellNode[] {
    return this.cells.all.filter((n) => n.calculates)
  }
  #connect(): readonly CellNode[] {
    const nodes = [...this.cells.all],
      followers = new Map<CellNode, CellNode[]>(),
      orphans: CellNode[] = []
    for (const node of nodes) {
      const cell = this.cells.cellOf(node)
      const shape = this.cells.shapeOf(node)
      if (shape !== undefined) this.#link(node, shape)
      if (node.kind === 'typed') node.value = this.desk.precise(node, node.value)
      if (node.kind !== 'shown') continue
      const from = cell?.spilledFrom,
        owner = from === undefined ? undefined : this.cells.keyed(node.at.sheetId, from.row, from.column, false)
      if (owner === undefined || !this.#fills(owner) || this.#leftOver(node, owner)) {
        node.kind = 'typed'
        node.value = null
        node.state = 'none'
        orphans.push(node)
        continue
      }
      node.owner = owner
      owner.addUser(node)
      if (owner.kind === 'data table') {
        node.kind = 'data table'
        continue
      }
      const all = followers.get(owner)
      if (all === undefined) followers.set(owner, [node])
      else all.push(node)
    }
    for (const [owner, all] of followers) this.spills.adopt(owner, all)
    return orphans
  }
  #fills(owner: CellNode): boolean {
    const formula = this.cells.cellOf(owner)?.formula
    return formula !== undefined && formula.kind !== 'plain'
  }
  #leftOver(node: CellNode, owner: CellNode): boolean {
    const area = owner.kind === 'spilling' ? undefined : this.cells.cellOf(owner)?.formula?.area,
      sheet = this.cells.sheet(node.at.sheet),
      box = area === undefined || sheet === undefined ? undefined : boxIn(sheet, area)
    return (
      box !== undefined &&
      (node.at.row < box.fromRow ||
        node.at.row > box.toRow ||
        node.at.column < box.fromColumn ||
        node.at.column > box.toColumn)
    )
  }
  #link(node: CellNode, shape: FormulaShape): void {
    node.program = this.desk.programs.program(shape, node)
    this.desk.programs.link(node)
    this.standing.link(node, this.desk.names)
  }
  readonly asking = (kind: BesideCells): readonly CellNode[] => [
    ...(kind === 'merges' ? this.spills.owners : []),
    ...this.desk.asking(kind),
    ...this.standing.asking(kind),
  ]
  readNamesAgain(): readonly CellNode[] {
    const using = [...this.standing.mentioning]
    this.desk.readNamesAgain()
    for (const node of using) {
      this.standing.unlink(node)
      this.standing.link(node, this.desk.names)
    }
    return [...using, ...this.asking('names')]
  }
  replace(node: CellNode): { readonly changed: boolean; readonly freed: readonly CellNode[] } {
    const cell = this.cells.cellOf(node),
      { program, kind, value, state, owner } = node,
      shape = this.cells.shapeOf(node)
    const same = program?.shape !== undefined && program.shape === shape,
      follows = owner !== undefined && cell?.spilledFrom !== undefined
    if (same || follows) {
      if (!this.desk.roundsAsShown && state === (cell?.result?.state ?? 'none') && agree(value, shownValue(cell)))
        return { changed: false, freed: [] }
      load(node, cell)
      node.kind = kind
      return { changed: true, freed: [] }
    }
    if (program !== undefined) this.desk.programs.unlink(node)
    this.standing.unlink(node)
    owner?.dropUser(node)
    node.owner = undefined
    node.program = undefined
    node.rank = 0
    this.#evaluation.drop(node)
    this.desk.forgetCell(node)
    const freed = this.spills.drop(node)
    load(node, cell)
    if (cell?.spilledFrom !== undefined) {
      node.kind = 'typed'
      node.value = null
      node.state = 'none'
    }
    if (node.kind === 'typed') node.value = this.desk.precise(node, node.value)
    if (shape !== undefined) this.#link(node, shape)
    return {
      changed: program !== undefined || shape !== undefined || owner !== undefined || !sameScalar(value, node.value),
      freed,
    }
  }
}
