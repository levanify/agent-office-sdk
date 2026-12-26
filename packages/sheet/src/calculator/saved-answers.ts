import type { Scalar } from '../model/cell.ts'
import type { OfferedResult } from '../model/workbook.ts'
import { steps, type CellNode, type State } from './cell-node.ts'
export interface Before {
  readonly iteration?: CellNode['iteration']
  readonly state: State
  readonly value: Scalar
  readonly relies: boolean
}
export function put(node: CellNode, state: State, value: Scalar): void {
  node.state = state
  node.value = value
}

interface Answer {
  readonly reads: string
  readonly state: State
  readonly value: Scalar
}
export class SavedAnswers {
  readonly #answers = new Map<string, Answer>()
  readonly #offered = new Map<string, Omit<OfferedResult, 'sheet' | 'row' | 'column'>>()
  readonly #drawn = new Map<string, Answer>()
  readonly #read: (node: CellNode) => string | undefined
  readonly #capture: (node: CellNode) => string
  readonly #seed: () => number
  constructor(read: (node: CellNode) => string | undefined, capture: (node: CellNode) => string, seed: () => number) {
    this.#read = read
    this.#capture = capture
    this.#seed = seed
  }
  readonly forgetAnswer = (node: CellNode): void => {
    this.#answers.delete(node.name)
  }
  readonly offer = ({ sheet, row, column, ...its }: OfferedResult): void => {
    const name = `${sheet}/${row}/${column}`
    if (its.value === undefined) this.#answers.delete(name)
    else this.#offered.set(name, its)
  }
  readonly savedAnswer = (node: CellNode): Omit<OfferedResult, 'sheet' | 'row' | 'column'> | undefined => {
    const answer = this.#answers.get(node.name)
    return answer?.state !== 'saved' || node.state !== 'saved' ? undefined : answer
  }
  takeOffered(node: CellNode): void {
    const offered = this.#offered.get(node.name)
    if (offered?.value === undefined) return
    this.#offered.delete(node.name)
    const reads = this.#read(node) ?? ''
    if (offered.reads === undefined || offered.reads === reads)
      this.#answers.set(node.name, { reads, state: 'saved', value: offered.value })
  }
  answered(node: CellNode): readonly [State, Scalar] | undefined {
    const answer = this.#answers.get(node.name)
    return answer === undefined || this.#read(node) !== answer.reads ? undefined : [answer.state, answer.value]
  }
  rememberDraws(nodes: Iterable<CellNode>, hasList: (node: CellNode) => boolean): void {
    for (const node of nodes)
      if (node.usable && node.step === steps.done && !hasList(node))
        this.#drawn.set(this.#drawName(node), this.#answerOf(node))
  }
  #drawName(node: CellNode): string {
    return `${node.name}@${this.#seed()}`
  }
  drew(node: CellNode): Answer | undefined {
    const drew = this.#drawn.get(this.#drawName(node))
    return drew === undefined || this.#read(node) !== drew.reads ? undefined : drew
  }
  remember(nodes: Iterable<CellNode>, onlyExcel: ReadonlySet<CellNode>): void {
    for (const node of nodes)
      if ((onlyExcel.has(node) || node.relies) && (node.state === 'saved' || node.state === 'may_be_old'))
        this.#answers.set(node.name, this.#answerOf(node))
  }
  #answerOf(node: CellNode): Answer {
    const reads = this.#capture(node)
    return { reads, state: node.state, value: node.value }
  }
}
export function old(was: Before): readonly [State, Scalar] {
  switch (was.state) {
    case 'none':
    case 'missing':
      return ['missing', null]
    case 'may_be_old':
    case 'out_of_date':
      return ['out_of_date', was.value]
    case 'saved':
      return ['out_of_date', was.value]
    case 'calculated':
      return was.relies && (typeof was.value !== 'object' || was.value === null)
        ? ['out_of_date', was.value]
        : ['missing', null]
  }
}
