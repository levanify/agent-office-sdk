import { element, type Element } from '@office/ooxml'
import { put } from '../model/tree.ts'
import type { FieldPart } from './fields.ts'
import type { Mark, RunLook } from './run-look.ts'

const plain: ReadonlyMap<number, () => Element> = new Map([
  [9, () => element('w:tab')],
  [11, () => element('w:br')],
  [12, () => element('w:br', { 'w:type': 'page' })],
  [14, () => element('w:br', { 'w:type': 'column' })],
  [30, () => element('w:noBreakHyphen')],
  [31, () => element('w:softHyphen')],
])
const mended = (text: string): string =>
  text.replaceAll(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]|[\uFFFE\uFFFF]/g, '\uFFFD')
const wrapped = (name: string, mark: Mark, id: number, inside: Element): Element =>
  element(name, { 'w:id': id, 'w:author': mark.by, 'w:date': mark.at }, [inside])
export class RunWriter {
  readonly #out: Element[] = []
  readonly #nextId: () => number
  constructor(nextId: () => number) {
    this.#nextId = nextId
  }
  get made(): readonly Element[] {
    return this.#out
  }
  beside(elements: readonly Element[]): void {
    this.#out.push(...elements)
  }
  words(text: string, look: RunLook, isCode: boolean): void {
    if (text === '') return
    const gone = look.deleted !== undefined,
      name = isCode ? (gone ? 'w:delInstrText' : 'w:instrText') : gone ? 'w:delText' : 'w:t',
      whole = mended(text)
    this.run(look, element(name, whole.trim() === whole ? {} : { 'xml:space': 'preserve' }, [whole]))
  }
  letter(letter: number, look: RunLook): boolean {
    const make = plain.get(letter)
    if (make === undefined) return false
    this.run(look, make())
    return true
  }
  field(part: FieldPart, look: RunLook): void {
    this.run(look, element('w:fldChar', { 'w:fldCharType': part }))
  }
  reference(name: string, id: number, look: RunLook, own = false): void {
    this.run(look, element(name, { 'w:customMarkFollows': own ? '1' : undefined, 'w:id': id }))
  }
  run({ look, inserted, deleted }: RunLook, inside: Element): void {
    let run = element('w:r', {}, look.children.length === 0 ? [inside] : [look, inside])
    if (deleted !== undefined) run = wrapped('w:del', deleted, this.#nextId(), run)
    if (inserted !== undefined) run = wrapped('w:ins', inserted, this.#nextId(), run)
    this.#out.push(run)
  }
}
export function markLook({ look, inserted, deleted }: RunLook, nextId: () => number): Element | undefined {
  let out = look
  for (const [name, mark] of [
    ['w:ins', inserted],
    ['w:del', deleted],
  ] as const)
    if (mark !== undefined) out = put(out, element(name, { 'w:id': nextId(), 'w:author': mark.by, 'w:date': mark.at }))
  return out.children.length === 0 ? undefined : out
}
