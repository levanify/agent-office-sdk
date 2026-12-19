import { isRefusal, OpenArtifact, refuse, type ArtifactType, type Attempt, type Context, type Place, type RawEdit, type Recorded, type Refusal } from '@office/core'
import type { FontBook, Pages } from '@office/draw'
import { scenariosOn, type ScenarioInfo } from '../model/scenario-status.ts'
import { pivotsOn, type PivotInfo } from '../model/pivot-status.ts'
import type { CellValue } from '../changing/inputs.ts'
import { arrive, leaveAsOffice, type Left } from '../file/office-file.ts'
import { openSnapshot } from '../file/snapshot.ts'
import type { Copy } from '../file/what-leaves.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { contentOf, type Content } from '../read/content.ts'
import { differencesOf, type Difference } from '../read/differences.ts'
import { boxName, cellName, placeAt, spotIn } from '../read/places.ts'
import { rowsBehind, type PivotPage, type PivotRows } from '../read/pivot-rows.ts'
import { pagesAt } from '../read/shown-pages.ts'

type Engine = ArtifactType<'spreadsheet', WorkbookReader, Workbook>
type Open = OpenArtifact<WorkbookReader, Workbook>
type Operation = 'edit' | 'undo' | 'redo'
export interface WorkbookHost { readonly context: () => Context }
export interface WorkbookEvent { readonly kind: Operation | 'disposed'; readonly revision: number; readonly recalculated: number }
export interface WorkbookRange {
  readonly place: Place
  readonly read: (page?: { readonly after?: string; readonly limit?: number }) => Content | Refusal
  readonly set: (values: readonly (readonly CellValue[])[]) => WorkbookEvent | Refusal
  readonly pages: (fonts: FontBook) => Pages | Refusal
}
const closed = (): Refusal => refuse('deleted', 'This workbook session is closed')
const removed = (): Refusal => refuse('deleted', 'This range has been deleted')

export class WorkbookSession<Edit extends RawEdit> {
  readonly notes: readonly string[]
  #open: Open | undefined
  #host: WorkbookHost | undefined
  #revision = 0
  readonly #past: Recorded[] = []
  readonly #future: Recorded[] = []
  readonly #listeners = new Set<(event: WorkbookEvent) => void>()
  constructor(engine: Engine, snapshot: Uint8Array, host: WorkbookHost, notes: readonly string[] = []) {
    this.#open = new OpenArtifact(engine, snapshot)
    this.#host = host
    this.notes = notes
  }
  get revision(): number { return this.#revision }
  get disposed(): boolean { return this.#open === undefined }
  onChange(listener: (event: WorkbookEvent) => void): () => void {
    if (!this.disposed) this.#listeners.add(listener)
    return () => { this.#listeners.delete(listener) }
  }
  dispose(): void {
    if (this.disposed) return
    this.#open = undefined
    this.#host = undefined
    this.#past.length = 0
    this.#future.length = 0
    const listeners = [...this.#listeners]
    this.#listeners.clear()
    for (const listener of listeners) listener({ kind: 'disposed', revision: this.#revision, recalculated: 0 })
  }
  save(): Uint8Array | Refusal { return this.#open?.save() ?? closed() }
  pivotRows(address: string, page?: PivotPage): PivotRows | Refusal {
    return this.#open === undefined ? closed() : rowsBehind(this.#open.reader, this.#revision, address, page)
  }
  scenarios(): readonly ScenarioInfo[] | Refusal {
    if (this.#open === undefined) return closed()
    return this.#open.reader.sheets.flatMap(scenariosOn)
  }
  pivots(): readonly PivotInfo[] | Refusal {
    if (this.#open === undefined) return closed()
    const book = this.#open.reader
    return book.sheets.flatMap((sheet) => pivotsOn(book, sheet))
  }
  exportOffice(copy: Copy = 'full'): Left | Refusal {
    if (this.#open === undefined || this.#host === undefined) return closed()
    const { now, cut } = this.#host.context()
    return leaveAsOffice(this.#open.reader, copy, now, cut)
  }
  compare(snapshot: Uint8Array): { readonly revision: number; readonly differences: readonly Difference[] } | Refusal {
    if (this.#open === undefined) return closed()
    return { revision: this.#revision, differences: differencesOf(openSnapshot(snapshot), this.#open.reader) }
  }
  range(address: string): WorkbookRange | Refusal {
    if (this.#open === undefined) return closed()
    const place = placeAt(this.#open.reader, address)
    if (place === undefined) return refuse('invalid', 'No such cell, range, worksheet or defined name')
    return {
      place,
      read: ({ after, limit = 500 } = {}) => {
        if (this.#open === undefined) return closed()
        if (!Number.isInteger(limit) || limit < 1 || limit > 10_000) return refuse('invalid', 'Choose between one and 10,000 rows')
        const spot = spotIn(this.#open.reader, place)
        return spot === undefined ? removed() : contentOf(this.#open.reader, { place: boxName(spot), after, limit })
      },
      set: (values) => {
        if (this.#open === undefined) return closed()
        const spot = spotIn(this.#open.reader, place)
        if (spot === undefined) return removed()
        const { sheet, box } = spot, width = box.toColumn - box.fromColumn + 1
        if (values.length !== box.toRow - box.fromRow + 1 || values.some((row) => row.length !== width)) return refuse('invalid', 'The values must fill exactly this range')
        return this.#apply([{ edit: 'setCells', at: cellName(sheet, box.fromRow, box.fromColumn), values }])
      },
      pages: (fonts) => {
        if (this.#open === undefined) return closed()
        const spot = spotIn(this.#open.reader, place)
        return spot === undefined ? removed() : pagesAt(this.#open.reader, boxName(spot), fonts)
      },
    }
  }
  readonly edit = (edits: readonly Edit[]): WorkbookEvent | Refusal => this.#apply(edits)
  recalculate(random = false): WorkbookEvent | Refusal { return this.#apply([{ edit: 'recalculate', random }]) }
  undo(): WorkbookEvent | Refusal { return this.#reverse('undo', this.#past) }
  redo(): WorkbookEvent | Refusal { return this.#reverse('redo', this.#future) }
  #apply(edits: readonly RawEdit[]): WorkbookEvent | Refusal {
    if (this.#open === undefined || this.#host === undefined) return closed()
    if (edits.length === 0) return refuse('nothing_to_change', 'Supply at least one edit')
    const context = this.#host.context()
    return this.#record('edit', this.#open.request(edits, context, { now: context.now, fresh: 'no' }))
  }
  #reverse(kind: 'undo' | 'redo', stack: readonly Recorded[]): WorkbookEvent | Refusal {
    if (this.#open === undefined || this.#host === undefined) return closed()
    const prior = stack.at(-1)
    if (prior === undefined) return refuse('nothing_to_change', `Nothing to ${kind}`)
    return this.#record(kind, this.#open.accept(prior.undo, { now: this.#host.context().now, fresh: 'no' }, {}, 'undo'))
  }
  #record(kind: Operation, result: Recorded | Attempt): WorkbookEvent | Refusal {
    if ('refusal' in result) return result.refusal
    if (kind === 'edit') this.#future.length = 0
    else if (kind === 'undo') this.#past.pop()
    else this.#future.pop()
    if (kind === 'undo') this.#future.push(result)
    else this.#past.push(result)
    const event = { kind, revision: ++this.#revision, recalculated: result.moved }
    const listeners = [...this.#listeners]
    for (const listener of listeners) listener(event)
    return event
  }
}

export class WorkbookFactory<Edit extends RawEdit> {
  readonly #engine: Engine
  constructor(engine: Engine) { this.#engine = engine }
  create(title: string, host: WorkbookHost): WorkbookSession<Edit> { return this.open(this.#engine.empty(title), host) }
  open(snapshot: Uint8Array, host: WorkbookHost): WorkbookSession<Edit> { return new WorkbookSession(this.#engine, snapshot, host) }
  importOffice(bytes: Uint8Array, name: string, host: WorkbookHost): WorkbookSession<Edit> | Refusal {
    const read = arrive(bytes, name)
    return isRefusal(read) ? read : new WorkbookSession(this.#engine, read.snapshot, host, read.notes)
  }
}
