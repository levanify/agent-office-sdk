import { addAll } from '../model/extremes.ts'
import { shownValue, type Scalar } from '../model/cell.ts'
import { hashed } from '../values/hashing.ts'
import { Block, Lambda, Range, rangesIn } from '../values/value.ts'
import { tellsOfAge } from './agreeing.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import type { Desktop } from './desktop.ts'
import type { Evaluation } from './evaluation.ts'
import type { RustCells } from './rust-cells.ts'
import type { Standing } from './standing.ts'
import { textOf } from './programs.ts'
import { referencesOf } from './resolving.ts'
import { tableEdges } from './table-plan.ts'

const mostWoken = 200_000
const token = (value: Scalar): string =>
  value === null
    ? '_'
    : typeof value === 'object'
      ? `e${value.error}`
      : typeof value === 'string'
        ? `s${value.length}:${value}`
        : typeof value === 'number'
          ? `n${value}`
          : `b${value}`

export class Reads {
  readonly #cells: Cells
  readonly #desk: Desktop
  readonly #evaluation: Evaluation
  readonly #standing: Standing
  #tables = new Map<CellNode, string>()
  readonly #withMany = new Set<CellNode>()
  #changed: ReadonlySet<CellNode> = new Set()
  constructor(cells: Cells, desk: Desktop, evaluation: Evaluation, standing: Standing) {
    this.#cells = cells
    this.#desk = desk
    this.#evaluation = evaluation
    this.#standing = standing
  }
  readonly begin = (changed: ReadonlySet<CellNode>): void => {
    this.#tables = new Map()
    this.#changed = changed
  }
  readonly readTablesAgain = (): void => {
    this.#tables = new Map()
  }

  readonly fingerprint = (node: CellNode): string => {
    if (node.kind !== 'data table') return this.#printOf(node)
    const owner = node.owner ?? node,
      known = this.#tables.get(owner) ?? this.#behindTable(owner)
    this.#tables.set(owner, known)
    return known
  }
  #printOf(node: CellNode): string {
    const { program } = node
    if (program === undefined) return ''
    const named = this.#ranges(node, (problem) => problem),
      text = textOf(node)
    let a = hashed(text),
      b = hashed(text, 5_381),
      size = 0
    const add = (text: string): void => {
      a = hashed(text, a)
      b = hashed(text, b ^ 0x5bd1e995)
      size++
    }
    add(
      this.#stamps(
        node,
        named.filter((n) => typeof n !== 'string'),
      ),
    )
    for (const found of named) {
      if (typeof found === 'string') {
        add(found)
        continue
      }
      add(`${found.rows}x${found.columns}`)
      this.#cells.each(
        found,
        (n) => {
          this.#evaluation.finish(n)
          if (n.value === null && n.usable) return
          add(
            `${n.at.row - found.fromRow},${n.at.column - found.fromColumn}${n.usable ? '' : n.state}${token(n.value)}`,
          )
        },
        (value, row, column) => {
          if (value !== null) add(`${row - found.fromRow},${column - found.fromColumn}${token(value)}`)
        },
      )
    }
    return `${size}:${a}:${b}`
  }
  #ranges(node: CellNode, say: (problem: string) => string): readonly (Range | string)[] {
    const { program } = node
    if (program === undefined) return []
    const references = referencesOf(this.#cells, node),
      found: (Range | string)[] = [...rangesIn(references)]
    for (const look of program.pattern?.lookups ?? []) {
      const value = this.#evaluation.attempt(() => look({ references, words: undefined }))
      if (value === undefined) found.push(say('nobody knows'))
      else if (value instanceof Block)
        found.push(
          say(
            `${value.rows}x${value.columns} ${value.filled.rows}x${value.filled.columns} ${[...value.filled.values, value.filled.rest].map(token).join(' ')}`,
          ),
        )
      else if (value instanceof Lambda) found.push(say(this.#standing.reachOf(node)?.text ?? ''))
      else {
        const ranges = rangesIn([value])
        if (ranges.length > 0) addAll(found, ranges)
        else if (typeof value !== 'object' || value === null || 'error' in value) found.push(say(token(value)))
      }
    }
    if (program.pattern?.words === true) found.push(say(`round ${this.#evaluation.round}`))
    return found
  }
  #behindTable(owner: CellNode): string {
    if (this.#withMany.has(owner)) return this.#behindMany(owner)
    const seen = new Set<CellNode>([owner]),
      waiting: Range[] = [...this.inputs(owner)]
    let asleep = 0,
      a = hashed(textOf(owner)),
      b = hashed(this.#standing.mayReadMore(owner) ? `round ${this.#evaluation.round}` : 'table')
    const add = (text: string): void => {
      a = (a + hashed(text)) >>> 0
      b = (b ^ hashed(text, 97)) >>> 0
    }
    const walked = new Set<string>()
    for (let range = waiting.pop(); range !== undefined; range = waiting.pop()) {
      const span = `${range.sheet}:${range.fromRow}:${range.fromColumn}:${range.toRow}:${range.toColumn}`
      if (!range.single && walked.has(span)) continue
      if (!range.single) walked.add(span)
      asleep += this.#cells.asleepIn(range)
      if (asleep > mostWoken) {
        this.#withMany.add(owner)
        return this.#behindMany(owner)
      }
      this.#cells.each(range, (cell) => {
        this.#evaluation.finish(cell)
        const n = this.#toldBy(cell)
        if (seen.has(n) || (n.kind === 'data table' && (n.owner ?? n) === owner)) return
        seen.add(n)
        this.#evaluation.finish(n)
        add(`${n.name}${this.#contentOf(n)}`)
        addAll(waiting, this.inputs(n))
      })
    }
    return `${seen.size}:${a}:${b}`
  }
  #behindMany(owner: CellNode): string {
    const { rust } = this.#cells
    if (rust === undefined || (this.#evaluation.mood !== 'opening' && this.#hasMoved(rust, owner)))
      return `round ${this.#evaluation.round}`
    return `${textOf(owner)} ${rust.contents} ${this.#stamps(owner, [])} ${hashed(this.#desk.names.everything)}`
  }
  #hasMoved(rust: RustCells, owner: CellNode): boolean {
    return rust.differing.some((at) => {
      const node = this.#cells.awake(at),
        sheet = this.#cells.sheet(at.sheet),
        row = sheet?.rows.keyAt(at.row),
        column = sheet?.columns.keyAt(at.column)
      if (row === undefined || column === undefined || (node !== undefined && (node.owner ?? node) === owner))
        return false
      const saved = shownValue(sheet?.cell(row, column))
      return tellsOfAge({ saved, calculated: rust.peek(at.sheet, at.row, at.column) })
    })
  }
  #toldBy(node: CellNode): CellNode {
    const { kind, owner, state } = node
    return kind === 'shown' && owner !== undefined && state === 'calculated' && owner.state === 'calculated'
      ? owner
      : node
  }
  #stamps(node: CellNode, ranges: readonly Range[]): string {
    return this.#desk.stampsOf(
      node,
      [...this.#standing.declared(node), ...(node.kind === 'spilling' ? ['merges' as const] : [])],
      ranges,
    )
  }
  #contentOf(node: CellNode): string {
    const { kind, state, value } = node
    if (kind === 'typed') return token(value)
    const reach = this.#standing.reachOf(node),
      said = `${textOf(node)}${reach?.text ?? ''}${reach?.readsNames === true ? this.#desk.names.everything : ''}${this.#stamps(node, this.inputs(node))}`
    return state === 'calculated' && !this.#evaluation.loops.has(node) && !this.#desk.asking('draws').has(node)
      ? said
      : `${said}${state}${token(value)}`
  }
  inputs(node: CellNode): readonly Range[] {
    if (node.kind === 'shown' || node.kind === 'data table') {
      const { owner } = node
      if (owner !== undefined)
        return [new Range(owner.at.sheet, owner.at.row, owner.at.column, owner.at.row, owner.at.column)]
    }
    return [
      ...rangesIn(referencesOf(this.#cells, node)),
      ...(this.#standing.reachOf(node)?.ranges ?? []),
      ...this.#standing.triedBy(node),
      ...[...(node.watching ?? [])].map((w) => w.range),
      ...(node.kind === 'data table' ? tableEdges(this.#cells, node) : []),
    ]
  }
  readonly inputsMoved = (node: CellNode): boolean => {
    let moved = false
    for (const range of this.inputs(node))
      this.#cells.each(
        range,
        (n) => {
          if (this.#changed.has(n) || this.#evaluation.movedHere(n)) moved = true
        },
        () => undefined,
      )
    return moved
  }
}
