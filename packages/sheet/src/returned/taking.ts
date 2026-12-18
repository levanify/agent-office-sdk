import { type OpenArtifact, type Asked, type CameBack, type Context, type Place, type RawEdit, type Recorded, type Returning, type StoredEdit } from '@office/core'
import type { Step } from '../changing/step.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { shownAt } from '../read/places.ts'

export type Scratch = OpenArtifact<WorkbookReader, Workbook>
const mostTwins = 400
export class Taking {
  readonly mine: Scratch
  readonly gave: Scratch
  readonly came: WorkbookReader
  readonly who: Returning['who']
  readonly #context: Context
  readonly #now: string
  #edits: readonly StoredEdit[] = []
  #asks: readonly Asked[] = []
  #notes: ReadonlySet<string> = new Set()
  #twins: ReadonlySet<Place> = new Set()
  constructor(mine: Scratch, gave: Scratch, came: WorkbookReader, { ids, now, who }: Returning) {
    this.mine = mine
    this.gave = gave
    this.came = came
    this.who = who
    this.#now = now
    this.#context = { ids, author: '', now, linked: () => undefined, upload: () => undefined }
  }
  get ids(): Context['ids'] { return this.#context.ids }
  get told(): CameBack { return { edits: this.#edits, asks: this.#asks, notes: [...this.#notes], twins: [...this.#twins].slice(0, mostTwins) } }
  readonly note = (text: string): void => { this.#notes = new Set([...this.#notes, text]) }
  readonly twin = (place: Place): void => { this.#twins = new Set([...this.#twins, place]) }
  readonly ask = (place: Place, why: string, at = shownAt(this.mine.reader, place) ?? 'A place that is gone'): void => { if (!this.#asks.some((a) => a.place === place)) this.#asks = [...this.#asks, { place, shownAt: at, why }] }
  readonly both = (edits: readonly RawEdit[]): boolean => {
    const here = this.mine.request(edits, this.#context, undefined)
    if ('refusal' in here) return false
    if ('refusal' in this.gave.request(edits, this.#context, undefined)) { this.mine.takeBack(here); return false }
    this.#keep(here)
    return true
  }
  readonly put = (edit: string, recorded: unknown): boolean => {
    const done = this.mine.accept([{ edit, version: 1, recorded }], undefined, {}, 'undo')
    if ('refusal' in done) return false
    this.#keep(done)
    return true
  }
  readonly putBoth = (edit: string, here: unknown, there: unknown): boolean => {
    if (here === undefined || there === undefined || !this.put(edit, here)) return false
    const also = this.gave.accept([{ edit, version: 1, recorded: there }], undefined, {}, 'undo')
    return !('refusal' in also)
  }
  readonly steps = (steps: readonly Step[], what: string): void => { if (steps.length > 0 && !this.put('putBack', { steps })) this.note(`${what} was not taken over, as it does not fit this file`) }
  readonly trial = (edit: string, recorded: unknown): void => { this.mine.accept([{ edit, version: 1, recorded }], undefined, {}, 'undo') }
  readonly calculate = (): void => { this.mine.settle({ now: this.#now, fresh: 'no' }) }
  #keep(done: Recorded): void { this.#edits = [...this.#edits, ...done.edits] }
}
