import { leaveAsXlsb } from '../file/write-xlsb.ts'
import { leaveAsXls } from '../file/write-xls.ts'
import { leaveAsOds } from '../file/write-ods.ts'
import { prepareReport } from './workbook-report.ts'
import { formulaCatalog } from '../read/formula-catalog.ts'
import { functionToImport, namedFunctions, type NamedFunction, type FunctionImport } from '../read/named-functions.ts'
import {
  isRefusal,
  LocalSession,
  refuse,
  type CellFind,
  type FilterView,
  type DuplicateKeys,
  type SplitFields,
  type ArtifactType,
  type SessionEvent,
  type DelimitedInput,
  type DelimitedOutput,
  type SessionHost,
  type Place,
  type RawEdit,
  type Refusal,
} from '@office/core'
import {
  foreignFile,
  linkStatus,
  lockedCopy,
  staysProtected,
  unlocked,
  type FileProtection,
  type LinkStatus,
  type FontBook,
  type Pages,
} from '@office/draw'
import { scenariosOn, type ScenarioInfo } from '../model/scenario-status.ts'
import { pivotsOn, type PivotInfo } from '../model/pivot-status.ts'
import type { CellValue } from '../changing/inputs.ts'
import { arrive, leaveAsCsv, leaveAsOffice, type Left } from '../file/office-file.ts'
import { openSnapshot } from '../file/snapshot.ts'
import type { Copy } from '../file/what-leaves.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { contentOf, type Content } from '../read/content.ts'
import { outlineOf } from '../read/outline.ts'
import { objectsOf, type ObjectPage } from '../read/objects.ts'
import { differencesOf, type Difference } from '../read/differences.ts'
import { boxName, cellName, sheetAt, placeAt, spotIn } from '../read/places.ts'
import { rowsBehind, type PivotPage, type PivotRows } from '../read/pivot-rows.ts'
import { pagesAt } from '../read/shown-pages.ts'

type Engine = ArtifactType<'spreadsheet', WorkbookReader, Workbook>
export type WorkbookHost = SessionHost
export interface WorkbookSources {
  readonly outside: readonly { readonly name: string; readonly state: 'cached' }[]
  readonly links: readonly LinkStatus[]
}
export type WorkbookEvent = SessionEvent
export interface WorkbookRange {
  readonly place: Place
  readonly read: (page?: { readonly after?: string; readonly limit?: number }) => Content | Refusal
  readonly set: (values: readonly (readonly CellValue[])[]) => WorkbookEvent | Refusal
  readonly pages: (fonts: FontBook) => Pages | Refusal
}
const closed = (): Refusal => refuse('deleted', 'This workbook session is closed')
const removed = (): Refusal => refuse('deleted', 'This range has been deleted')

export class WorkbookSession<Edit extends RawEdit> {
  readonly #session: LocalSession<WorkbookReader, Workbook, Edit>
  get notes(): readonly string[] {
    return this.#session.notes
  }
  get revision(): number {
    return this.#session.revision
  }
  get disposed(): boolean {
    return this.#session.disposed
  }
  onChange(listener: (event: SessionEvent) => void): () => void {
    return this.#session.onChange(listener)
  }
  dispose(): void {
    this.#session.dispose()
  }
  save(): Uint8Array | Refusal {
    return this.#session.save()
  }
  readonly edit = (edits: readonly Edit[]): SessionEvent | Refusal => this.#session.edit(edits)
  readonly editAt = (baseRevision: number, edits: readonly Edit[]): SessionEvent | Refusal =>
    this.#session.editAt(baseRevision, edits)
  undo(): SessionEvent | Refusal {
    return this.#session.undo()
  }
  redo(): SessionEvent | Refusal {
    return this.#session.redo()
  }
  readonly #protection: FileProtection | undefined
  constructor(
    engine: Engine,
    snapshot: Uint8Array,
    host: WorkbookHost,
    notes?: readonly string[],
    protection?: FileProtection,
  ) {
    this.#protection = protection
    this.#session = new LocalSession(engine, snapshot, host, notes)
  }
  objects(
    place: string,
    page?: {
      readonly filterView?: FilterView
      readonly duplicates?: DuplicateKeys
      readonly split?: SplitFields
      readonly find?: CellFind
      readonly limit?: number
      readonly after?: string
    },
  ): ObjectPage | Refusal {
    return this.#session.reader === undefined
      ? closed()
      : objectsOf(this.#session.reader, {
          place,
          find: page?.find,
          split: page?.split,
          duplicates: page?.duplicates,
          filterView: page?.filterView,
          limit: page?.limit ?? 100,
          after: page?.after,
        })
  }
  outline(place?: string, page?: { readonly limit?: number; readonly after?: string }): ReturnType<typeof outlineOf> {
    return this.#session.reader === undefined
      ? closed()
      : outlineOf(this.#session.reader, { place, limit: page?.limit ?? 100, after: page?.after })
  }
  pivotRows(address: string, page?: PivotPage): PivotRows | Refusal {
    return this.#session.reader === undefined
      ? closed()
      : rowsBehind(this.#session.reader, this.revision, address, page)
  }
  sources(): WorkbookSources | Refusal {
    const book = this.#session.reader,
      host = this.#session.host
    if (book === undefined || host === undefined) return closed()
    const context = host.context(),
      links = book.margin.links
    return {
      outside: book.outside.map(({ name }) => ({ name, state: 'cached' })),
      links: links.map((link) => linkStatus(context, link, book.addressOf(link.at) ?? link.id, links)),
    }
  }
  namedFunctions(): readonly NamedFunction[] | Refusal {
    const book = this.#session.reader
    return book === undefined ? closed() : namedFunctions(book)
  }
  readonly importFunction = (
    source: WorkbookSession<Edit>,
    name: string,
    options: FunctionImport = {},
  ): WorkbookEvent | Refusal => {
    const from = source.#session.reader,
      into = this.#session.reader
    if (from === undefined || into === undefined) return closed()
    const edit = functionToImport(from, into, name, options)
    return isRefusal(edit) ? edit : this.#session.applyBatch([edit])
  }
  scenarios(): readonly ScenarioInfo[] | Refusal {
    if (this.#session.reader === undefined) return closed()
    return this.#session.reader.sheets.flatMap(scenariosOn)
  }
  pivots(): readonly PivotInfo[] | Refusal {
    if (this.#session.reader === undefined) return closed()
    const book = this.#session.reader
    return book.sheets.flatMap((sheet) => pivotsOn(book, sheet))
  }
  #leaving(): WorkbookReader | Refusal {
    if (this.#session.reader === undefined) return closed()
    return this.#protection === undefined ? this.#session.reader : staysProtected()
  }
  exportDelimited(format: 'csv' | 'tsv', place?: string, settings?: DelimitedOutput): Left | Refusal {
    const book = this.#leaving()
    if (isRefusal(book)) return book
    const sheet = sheetAt(book, place)
    return isRefusal(sheet) ? sheet : leaveAsCsv(book, sheet, format, settings)
  }
  exportOds(copy: Copy = 'full'): Left | Refusal {
    const book = this.#leaving()
    return isRefusal(book) ? book : leaveAsOds(book, copy)
  }
  exportXls(copy: Copy = 'full', place?: string): Left | Refusal {
    const book = this.#leaving()
    return isRefusal(book) ? book : leaveAsXls(book, copy, place)
  }
  exportXlsb(copy: Copy = 'full', place?: string): Left | Refusal {
    const book = this.#leaving()
    return isRefusal(book) ? book : leaveAsXlsb(book, copy, place)
  }
  exportOffice(copy: Copy = 'full'): Left | Refusal {
    const book = this.#leaving()
    return isRefusal(book) ? book : this.#write(copy)
  }
  async exportProtected(
    protection = this.#protection,
    copy: Copy = 'full',
  ): Promise<(Left & { readonly revision: number }) | Refusal> {
    const { revision } = this,
      left = this.#write(copy)
    if (isRefusal(left)) return left
    if (protection === undefined) return refuse('invalid', 'Supply an encryption provider, a file name and a key')
    const bytes = await lockedCopy(left.bytes, protection)
    return isRefusal(bytes) ? bytes : { ...left, bytes, revision }
  }
  #write(copy: Copy): Left | Refusal {
    if (this.#session.reader === undefined || this.#session.host === undefined) return closed()
    const { now, cut } = this.#session.host.context()
    return leaveAsOffice(this.#session.reader, copy, now, cut)
  }
  compare(snapshot: Uint8Array): { readonly revision: number; readonly differences: readonly Difference[] } | Refusal {
    if (this.#session.reader === undefined) return closed()
    return { revision: this.revision, differences: differencesOf(openSnapshot(snapshot), this.#session.reader) }
  }
  range(address: string): WorkbookRange | Refusal {
    if (this.#session.reader === undefined) return closed()
    const place = placeAt(this.#session.reader, address)
    if (place === undefined) return refuse('invalid', 'No such cell, range, worksheet or defined name')
    return {
      place,
      read: ({ after, limit = 500 } = {}) => {
        if (this.#session.reader === undefined) return closed()
        if (!Number.isInteger(limit) || limit < 1 || limit > 10_000)
          return refuse('invalid', 'Choose between one and 10,000 rows')
        const spot = spotIn(this.#session.reader, place)
        return spot === undefined ? removed() : contentOf(this.#session.reader, { place: boxName(spot), after, limit })
      },
      set: (values) => {
        if (this.#session.reader === undefined) return closed()
        const spot = spotIn(this.#session.reader, place)
        if (spot === undefined) return removed()
        const { sheet, box } = spot,
          width = box.toColumn - box.fromColumn + 1
        if (values.length !== box.toRow - box.fromRow + 1 || values.some((row) => row.length !== width))
          return refuse('invalid', 'The values must fill exactly this range')
        return this.#session.applyBatch([
          { edit: 'setCells', at: cellName(sheet, box.fromRow, box.fromColumn), values },
        ])
      },
      pages: (fonts) => {
        if (this.#session.reader === undefined || this.#session.host === undefined) return closed()
        const spot = spotIn(this.#session.reader, place)
        return spot === undefined
          ? removed()
          : pagesAt(this.#session.reader, boxName(spot), fonts, undefined, this.#session.host.context().now)
      },
    }
  }
  recalculate(random = false): WorkbookEvent | Refusal {
    return this.#session.applyBatch([{ edit: 'recalculate', random }])
  }
}

export class WorkbookFactory<Edit extends RawEdit> {
  readonly formulas = formulaCatalog
  readonly prepareReport = prepareReport
  readonly #engine: Engine
  constructor(engine: Engine) {
    this.#engine = engine
  }
  create(title: string, host: WorkbookHost): WorkbookSession<Edit> {
    return this.open(this.#engine.empty(title), host)
  }
  open(snapshot: Uint8Array, host: WorkbookHost): WorkbookSession<Edit> {
    return new WorkbookSession(this.#engine, snapshot, host)
  }
  importOffice(
    bytes: Uint8Array,
    name: string,
    host: WorkbookHost,
    settings?: DelimitedInput,
  ): WorkbookSession<Edit> | Refusal {
    const read = foreignFile(() => arrive(bytes, name, settings))
    return isRefusal(read) ? read : new WorkbookSession(this.#engine, read.snapshot, host, read.notes)
  }
  async openProtected(
    bytes: Uint8Array,
    host: WorkbookHost,
    protection: FileProtection,
  ): Promise<WorkbookSession<Edit> | Refusal> {
    const opened = await unlocked(bytes, protection)
    if (isRefusal(opened)) return opened
    const read = foreignFile(() => arrive(opened, protection.name))
    return isRefusal(read) ? read : new WorkbookSession(this.#engine, read.snapshot, host, read.notes, protection)
  }
}
