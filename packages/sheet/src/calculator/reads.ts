import type { Scalar } from '../model/cell.ts'
import { mostColumns } from '../model/ids.ts'
import { hashed } from '../values/hashing.ts'
import { Range, Several, type Value } from '../values/value.ts'
import { boxOfReference } from './formula-reference.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import type { Desktop } from './desktop.ts'
import type { Evaluation } from './evaluation.ts'

const token = (value: Scalar): string => value === null ? '_' : typeof value === 'object' ? `e${value.error}` : typeof value === 'string' ? `s${value.length}:${value}` : typeof value === 'number' ? `n${value}` : `b${value}`
export const rangesIn = (values: readonly Value[]): readonly Range[] => values.flatMap((v) => v instanceof Range ? [v] : v instanceof Several ? v.ranges : [])

export class Reads {
  readonly #cells: Cells
  readonly #desk: Desktop
  readonly #evaluation: Evaluation
  #tables = new Map<CellNode, string>()
  #changed: ReadonlySet<CellNode> = new Set()
  constructor(cells: Cells, desk: Desktop, evaluation: Evaluation) { this.#cells = cells; this.#desk = desk; this.#evaluation = evaluation }
  readonly begin = (changed: ReadonlySet<CellNode>): void => { this.#tables = new Map(); this.#changed = changed }

  readonly fingerprint = (node: CellNode): string => {
    if (node.kind !== 'data table') return this.#printOf(node)
    const owner = node.owner ?? node, known = this.#tables.get(owner) ?? this.#behindTable(owner)
    this.#tables.set(owner, known)
    return known
  }
  #printOf(node: CellNode): string {
    const { program } = node, { moment } = this.#desk
    if (program === undefined) return ''
    const named = this.#ranges(node, (problem) => problem)
    let a = hashed(program.text), b = hashed(program.text, 5_381), size = 0
    const add = (text: string): void => { a = hashed(text, a); b = hashed(text, b ^ 0x5bd1e995); size++ }
    if (this.#desk.daily.has(node)) add(`day ${moment?.day}`)
    for (const found of named) {
      if (typeof found === 'string') { add(found); continue }
      add(`${found.rows}x${found.columns}`)
      this.#cells.each(found, (n) => {
        this.#evaluation.finish(n)
        if (n.value === null && n.usable) return
        add(`${n.at.row - found.fromRow},${n.at.column - found.fromColumn}${n.usable ? '' : n.state}${token(n.value)}`)
      })
    }
    return `${size}:${a}:${b}`
  }
  #ranges(node: CellNode, say: (problem: string) => string): readonly (Range | string)[] {
    const { program } = node
    if (program === undefined) return []
    const found: (Range | string)[] = [...rangesIn(program.references)]
    for (const look of program.pattern?.lookups ?? []) {
      const value = this.#evaluation.attempt(() => look({ references: program.references, words: undefined }))
      if (value === undefined) found.push(say('nobody knows'))
      else { const ranges = rangesIn([value]); if (ranges.length > 0) found.push(...ranges); else if (typeof value !== 'object' || value === null || 'error' in value) found.push(say(token(value))) }
    }
    if (program.pattern?.words === true) found.push(say(`round ${this.#evaluation.round}`))
    return found
  }
  tableEdges(owner: CellNode): readonly Range[] {
    const sheet = this.#cells.sheet(owner.at.sheet), area = this.#cells.cellOf(owner)?.formula?.area, box = sheet === undefined || area === undefined ? undefined : boxOfReference(sheet, { shape: 'range', area })
    if (box === undefined) return []
    const row = Math.max(1, box.fromRow - 1), column = Math.max(1, box.fromColumn - 1)
    return [new Range(owner.at.sheet, row, column, row, Math.min(box.toColumn, mostColumns)), new Range(owner.at.sheet, row, column, box.toRow, column)]
  }
  #behindTable(owner: CellNode): string {
    const seen = new Set<CellNode>([owner]), waiting: Range[] = [...this.tableEdges(owner), ...rangesIn(owner.program?.references ?? [])]
    let a = hashed(owner.program?.text ?? ''), b = hashed('table')
    for (let range = waiting.pop(); range !== undefined; range = waiting.pop()) this.#cells.each(range, (n) => {
      if (seen.has(n) || n.kind === 'data table' && (n.owner ?? n) === owner) return
      seen.add(n)
      if (n.kind === 'typed' || !n.usable) { const text = `${n.name}${n.kind === 'typed' ? '' : n.state}${token(n.value)}`; a = a + hashed(text) >>> 0; b = (b ^ hashed(text, 97)) >>> 0; if (n.kind === 'typed') return }
      waiting.push(...this.inputs(n))
    })
    return `${seen.size}:${a}:${b}`
  }
  inputs(node: CellNode): readonly Range[] {
    if (node.kind === 'shown' || node.kind === 'data table') {
      const { owner } = node
      if (owner !== undefined) return [new Range(owner.at.sheet, owner.at.row, owner.at.column, owner.at.row, owner.at.column)]
    }
    return [...rangesIn(node.program?.references ?? []), ...[...(node.watching ?? [])].map((w) => w.range), ...(node.kind === 'data table' ? this.tableEdges(node) : [])]
  }
  readonly inputsMoved = (node: CellNode): boolean => {
    let moved = false
    for (const range of this.inputs(node)) this.#cells.each(range, (n) => { if (this.#changed.has(n) || this.#evaluation.movedHere(n)) moved = true })
    return moved
  }
}
