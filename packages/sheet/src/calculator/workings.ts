import { atOnce, type Start, type Steps } from '@office/core'
import { shownValue } from '../model/cell.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import type { BesideCells } from '../model/beside-cells.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { boxIn } from '../model/boxes.ts'
import { agree, sameScalar } from './agreeing.ts'
import type { CellNode } from './cell-node.ts'
import { besideOwner, Cells, type LineReading } from './cells.ts'
import { LentDesk } from './lent-desk.ts'
import { LentFunctions } from './lent-functions.ts'
import { load } from './loaded-cell.ts'
import { Desktop } from './desktop.ts'
import type { Evaluation } from './evaluation.ts'
import { Reads } from './reads.ts'
import { RustCells } from './rust-cells.ts'
import { suitsRust } from './suits-rust.ts'
import type { RustModule } from './rust-module.ts'
import { ShapeEncoder } from './rust-shapes.ts'
import { Ripple } from './ripple.ts'
import { ShiftedReferences } from './shifted-references.ts'
import { Spills } from './spills.ts'
import { askWhereCovered } from './room.ts'
import { Standing } from './standing.ts'
import { titlesOf } from './stamps.ts'

const cellsAtOnce = 2_000
export class Workings {
  readonly cells: Cells
  readonly desk: Desktop
  readonly reads: Reads
  readonly standing: Standing
  readonly spills: Spills
  readonly ripple: Ripple
  readonly #evaluation: Evaluation
  readonly #ownLinks = new Set<CellNode>()
  readonly #book: Workbook
  #titles: string
  #orphans: readonly CellNode[] = []
  constructor(
    book: Workbook,
    evaluation: Evaluation,
    readsLines?: LineReading,
    desk?: Desktop,
    start: Start = atOnce,
    engine?: RustModule,
  ) {
    desk?.leave()
    this.#book = book
    this.#titles = titlesOf(book)
    const filling: Steps<void>[] = [],
      rust =
        engine !== undefined && readsLines !== 'cell by cell' && suitsRust(book, engine.leastFormulas)
          ? new RustCells(engine, book)
          : undefined,
      cells = new Cells(book, readsLines, (steps) => void filling.push(steps), rust)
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
    evaluation.asleepWith((node) => this.spills.asleepBy(node)?.count ?? 0)
    evaluation.shareListsWith(rust)
    evaluation.forget()
    evaluation.sitAt(this.desk, this.reads, this.ripple)
    if (rust !== undefined) {
      const lent = new LentFunctions(new LentDesk(this.desk, cells, rust)),
        shifted = new ShiftedReferences(book, cells)
      rust.encodeWith(
        new ShapeEncoder(book, cells, this.desk, rust, lent),
        lent,
        shifted.isNeeded ? shifted : undefined,
      )
      cells.whenWoken((node) => {
        const shape = cells.shapeOf(node)
        if (shape === undefined) {
          const from = cells.cellOf(node)?.spilledFrom,
            owner = from === undefined ? undefined : cells.keyed(node.sheetId, from.row, from.column, false)
          node.owner = owner
          owner?.addUser(node)
          node.rank = (owner?.rank ?? 0) + besideOwner
          return
        }
        node.program = this.desk.programs.program(shape, node)
        this.standing.woken(node, this.desk.names)
      })
    }
    start(this.#connecting(filling))
  }
  *#connecting(filling: readonly Steps<void>[]): Steps<void> {
    for (const steps of filling) yield* steps
    this.#orphans = yield* this.#connect()
  }
  get orphans(): readonly CellNode[] {
    return this.#orphans
  }
  get calculating(): readonly CellNode[] {
    return this.cells.all.filter((n) => n.calculates)
  }
  #adoptSleeping(): void {
    this.cells.rust?.flush()
    if (this.cells.rust !== undefined) askWhereCovered(this.cells, this.cells.rust)
    for (const spill of this.cells.takeSpills()) {
      const owner = this.cells.at(spill.sheet, spill.row, spill.column)
      if (owner?.kind === 'spilling' && !this.cells.isGuest(owner)) this.spills.adoptAsleep(owner, spill)
      else this.cells.wakeSpill(spill)
    }
  }
  *#connect(): Steps<readonly CellNode[]> {
    this.#adoptSleeping()
    const nodes = [...this.cells.all],
      followers = new Map<CellNode, CellNode[]>(),
      orphans: CellNode[] = []
    for (const [i, node] of nodes.entries()) {
      if (i % cellsAtOnce === 0) yield
      const cell = this.cells.cellOf(node)
      const shape = this.cells.shapeOf(node)
      if (shape !== undefined) this.#link(node, shape, true)
      if (node.kind === 'typed') node.value = this.desk.precise(node, node.value)
      if (node.kind !== 'shown') {
        if (node.calculates) this.cells.rust?.putFormula(node, node.value, shape)
        continue
      }
      const from = cell?.spilledFrom,
        owner = from === undefined ? undefined : this.cells.keyed(node.at.sheetId, from.row, from.column, false)
      if (owner === undefined || !this.#fills(owner) || this.#leftOver(node, owner)) {
        node.kind = 'typed'
        node.value = null
        node.state = 'none'
        this.cells.rust?.put(node, null)
        orphans.push(node)
        continue
      }
      node.owner = owner
      owner.addUser(node)
      this.cells.rust?.putFormula(node, node.value, undefined)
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
    const kind = this.cells.shapeOf(owner)?.kind
    return kind !== undefined && kind !== 'plain'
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
  #link(node: CellNode, shape: FormulaShape, isOpening = false): void {
    node.program = this.desk.programs.program(shape, node)
    if (this.cells.rust === undefined || (!isOpening && node.kind === 'data table')) {
      this.desk.programs.link(node)
      this.#ownLinks.add(node)
    }
    this.standing.link(node, this.desk.names)
  }
  readonly asking = (kind: BesideCells): readonly CellNode[] => [
    ...(kind === 'merges' ? this.spills.owners : []),
    ...this.desk.asking(kind),
    ...this.standing.asking(kind),
  ]
  readNamesAgain(): boolean {
    this.cells.takeNewSheets()
    this.desk.readNamesAgain()
    this.cells.rust?.named.compare(this.desk.names)
    return this.cells.rust?.mostMeanOther === true
  }
  usersOfNames(): readonly CellNode[] {
    const { rust } = this.cells,
      named = rust === undefined ? [] : this.cells.wakeAll(rust.meaningOther),
      using = [...this.standing.mentioning].filter((node) => this.standing.meansOther(node, this.desk.names))
    for (const node of using) {
      this.standing.unlink(node)
      this.standing.link(node, this.desk.names)
    }
    const titles = titlesOf(this.#book),
      again = titles === this.#titles ? using : [...using, ...this.asking('names')]
    this.#titles = titles
    for (const node of new Set([...named, ...again]))
      if (node.calculates) rust?.putAwake(node, true, this.cells.shapeOf(node))
    return [...named, ...again]
  }
  replace(node: CellNode, hasSlept = false): { readonly changed: boolean; readonly freed: readonly CellNode[] } {
    const cell = this.cells.cellOf(node),
      { program, kind, value, state, owner } = node,
      shape = this.cells.shapeOf(node)
    const same = program?.shape !== undefined && program.shape === shape,
      follows = owner !== undefined && cell?.spilledFrom !== undefined,
      isKnown = !hasSlept || (follows && this.cells.rust?.isOwned(node, owner) === true)
    if (isKnown && (same || follows)) {
      if (!this.desk.roundsAsShown && state === (cell?.result?.state ?? 'none') && agree(value, shownValue(cell)))
        return { changed: false, freed: [] }
      load(node, cell)
      node.kind = kind
      return { changed: true, freed: [] }
    }
    if (program !== undefined && (this.cells.rust === undefined || this.#ownLinks.has(node)))
      this.desk.programs.unlink(node)
    this.standing.unlink(node)
    if (owner !== undefined) this.spills.followersOf(owner)
    else if (hasSlept) for (const near of this.spills.needing(node)) this.spills.followersOf(near)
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
    this.cells.rust?.putAwake(
      node,
      program !== undefined || shape !== undefined || owner !== undefined || hasSlept,
      shape,
    )
    return {
      changed:
        hasSlept ||
        program !== undefined ||
        shape !== undefined ||
        owner !== undefined ||
        !sameScalar(value, node.value),
      freed,
    }
  }
}
