import { KeptMarks } from './kept-marks.ts'
import type { Navigation, Viewport, PdfCopies } from '@office/pdf'
import type { DelimitedInput, DelimitedOutput, SlideOutput } from '@office/core'
import {
  isRefusal,
  OpenArtifact,
  refuse,
  type ArtifactType,
  type Attempt,
  type CameBack,
  type Change,
  type ChangesAsked,
  type Context,
  type EditsDone,
  type EditRole,
  type EditPrincipal,
  type ArtifactKind,
  type Guard,
  type PersonId,
  type Place,
  type RawEdit,
  type Recorded,
  type Refusal,
  type Returning,
  type Role,
  type Settled,
  type SettleContext,
  type Unsettled,
  type Steps,
  type StoredEdit,
  type Touch,
  type WhatChanged,
} from '@office/core'
import { weightOf } from './file-weight.ts'
import type { Pages, PictureCutter, SeenPart } from '@office/draw'
import type {
  FormulaListing,
  OfficeSelection,
  Comparing,
  CitedFile,
  CopyOf,
  Difference,
  GuardedPart,
  PlacedLink,
  ReadAsk,
  ReadPart,
  SearchEntry,
  ServedType,
  SourceValue,
  TrailOf,
  Written,
  Copy,
  WrittenFormat,
} from './served-type.ts'

export interface OpenFile {
  readonly type: ArtifactKind
  readonly checkEffects: (touches: readonly Touch[], principal: EditPrincipal | undefined) => Refusal | undefined
  readonly restrictions: () => string | undefined
  readonly request: (
    edits: readonly RawEdit[],
    context: Context,
    settle: SettleContext,
    guard?: Guard,
  ) => Recorded | Attempt
  readonly accept: (
    edits: readonly StoredEdit[],
    settle: SettleContext,
    guard?: Guard,
    from?: 'person' | 'undo' | 'projection',
    startsFrom?: readonly unknown[],
  ) => Recorded | Attempt
  readonly replay: (recorded: Pick<Recorded, 'edits' | 'results'>) => void
  readonly takeBack: (recorded: Pick<Recorded, 'undo' | 'resultsBefore'>) => void
  readonly clashes: (mine: readonly Touch[], theirs: readonly Touch[]) => boolean
  readonly settle: (context: SettleContext) => Settled
  readonly settledWith: (unsettled: Unsettled, context: SettleContext) => Settled
  readonly save: () => Uint8Array
  readonly exportSelection?: (selection: OfficeSelection) => Promise<Written | Refusal>
  readonly writeOffice: (how: {
    readonly copy: Copy
    readonly delimited?: DelimitedOutput | undefined
    readonly format: WrittenFormat
    readonly place: string | undefined
    readonly cut?: PictureCutter
    readonly title: string
    readonly tidy?: () => void
  }) => Written | Refusal
  readonly read: (ask: ReadAsk) => ReadPart | Refusal
  readonly searchEntries: () => readonly SearchEntry[]
  readonly pages: (place: string | undefined, title: string, slides?: SlideOutput, now?: string) => Pages | Refusal
  readonly seen: (place: string | undefined) => SeenPart | Refusal
  readonly placeOf: (address: string) => Place | undefined
  readonly selectionAt: (address: string) => Place | Refusal | undefined
  readonly selectionAddress: (place: string) => string | undefined
  readonly selectionAfter: (place: string, change: EditsDone) => string | undefined
  readonly caretAfter: (place: string, change: EditsDone) => string | undefined
  readonly shownAt: (place: Place) => string | undefined
  readonly valueAt: (address: string) => SourceValue | undefined
  readonly markOf: (place: Place) => string | undefined
  readonly marks: () => (place: Place) => string | undefined
  readonly links: (role?: Role) => readonly PlacedLink[]
  readonly linksShown: (role: Role, place: string | undefined) => readonly PlacedLink[]
  readonly cites: (role?: Role) => readonly CitedFile[]
  readonly leftAsItWas: (edits: readonly RawEdit[]) => readonly string[]
  readonly changed: (recorded: Recorded, asked: ChangesAsked) => WhatChanged
  readonly differences: (after: Uint8Array) => readonly Difference[]
  readonly guarded: () => readonly GuardedPart[]
  readonly copy: (of: CopyOf) => Uint8Array | Refusal
  readonly pdfBates?: () => readonly string[]
  readonly pdfViewport?: (request: Navigation) => Viewport | Refusal
  readonly clientSnapshot?: (role: Role) => Uint8Array
  readonly snapshotFor: (role: Role, cut?: PictureCutter, title?: string, editingAs?: PersonId) => Uint8Array
  readonly shownTo: (role: Role, cut?: PictureCutter) => unknown
  readonly changeFor: (recorded: Recorded, role: Role) => Recorded | 'open it again'
  readonly inNewestShape: (change: Change) => Change
  readonly signedBy: (edits: readonly StoredEdit[]) => readonly string[]
  readonly contentIn: (place: Place) => ReadonlyMap<Place, string>
  readonly cellsWritten: (edit: StoredEdit) => readonly Place[]
  readonly halvesOf: (edit: StoredEdit) => readonly StoredEdit[] | undefined
  readonly whatIsLeft: (edit: StoredEdit) => StoredEdit | undefined
  readonly overWhatIsThere: (edit: StoredEdit) => StoredEdit | undefined
  readonly without: (lost: ReadonlySet<string>, now: string) => OpenFile
  readonly close: () => void
}
export interface EditListing {
  readonly version: number
  readonly name: string
  readonly says: string
  readonly role: EditRole
  readonly refuses: readonly string[]
  readonly input: ArtifactType<string, never, never>['edits'][number]['input']
  readonly example: unknown
  readonly isSaid: boolean
}
export interface Served<Name extends ArtifactKind = ArtifactKind> {
  readonly pdfCopies?: PdfCopies
  readonly formulas?: readonly FormulaListing[]
  readonly capabilities: Readonly<Record<'office' | 'pages' | 'view' | 'links' | 'citations' | 'values', boolean>>
  readonly name: Name
  readonly common: readonly string[]
  readonly endings: readonly string[]
  readonly edits: readonly EditListing[]
  readonly records: readonly string[]
  readonly empty: (title: string) => Uint8Array
  readonly open: (snapshot: Uint8Array) => OpenFile
  readonly opening: (snapshot: Uint8Array) => Steps<OpenFile>
  readonly weighs: (snapshot: Uint8Array) => number
  readonly cameBack: ((how: Returning) => CameBack | Refusal) | undefined
  readonly wentIn: (recorded: Recorded) => string | undefined
  readonly trail: TrailOf
  readonly comparing?: Comparing
  readonly readOffice: (
    bytes: Uint8Array,
    name: string,
    settings?: DelimitedInput,
  ) => { readonly snapshot: Uint8Array; readonly notes: readonly string[] } | Refusal
}
export type Registry = ReadonlyMap<string, Served>

function newestOf(newest: (stored: StoredEdit) => StoredEdit | Refusal, change: Change): Change {
  const each = (stored: StoredEdit): StoredEdit => {
      const now = newest(stored)
      if (isRefusal(now)) throw new Error(now.message)
      return now
    },
    { edits, undo } = change.recorded,
    now = { edits: edits.map(each), undo: undo.map(each) }
  return now.edits.every((e, i) => e === edits[i]) && now.undo.every((e, i) => e === undo[i])
    ? change
    : { ...change, recorded: { ...change.recorded, ...now } }
}
export function serve<Reader, Writer extends Reader, Name extends ArtifactKind = ArtifactKind>(
  type: ServedType<Reader, Writer> & { readonly name: Name },
): Served<Name> {
  const { name } = type
  if (name !== type.core.name) throw new TypeError(`The ${name} provider uses the ${type.core.name} engine`)
  const office = [type.endings, type.readOffice, type.writeOffice].some((member) => member !== undefined)
  const links = [type.links, type.linksShown].some((member) => member !== undefined)
  if (
    office &&
    (!Array.isArray(type.endings) || typeof type.readOffice !== 'function' || typeof type.writeOffice !== 'function')
  )
    throw new TypeError(`The ${name} Office provider needs endings, readOffice and writeOffice`)
  for (const [format, writer] of [
    ['xls', 'writeXls'],
    ['xlsb', 'writeXlsb'],
  ] as const) {
    const enabled = type.endings?.includes(format) === true
    if (
      (enabled || type[writer] !== undefined) &&
      (!enabled || name !== 'spreadsheet' || typeof type[writer] !== 'function')
    )
      throw new TypeError(
        `An ${format.toUpperCase()} provider needs the spreadsheet engine, the ${format} ending and ${writer}`,
      )
  }
  if (
    type.delimited !== undefined &&
    (name !== 'spreadsheet' ||
      !office ||
      typeof type.delimited.read !== 'function' ||
      typeof type.delimited.write !== 'function')
  )
    throw new TypeError('Configured text settings require a workbook reader and writer')
  const ods = type.endings?.includes('ods') === true
  if ((ods || type.writeOds !== undefined) && (!ods || name !== 'spreadsheet' || typeof type.writeOds !== 'function'))
    throw new TypeError('An ODS provider needs the spreadsheet engine, the ods ending and writeOds')
  if (type.convert !== undefined && (name !== 'document' || typeof type.convert !== 'function'))
    throw new TypeError('Only a document provider can make other text files')
  if (links && (typeof type.links !== 'function' || typeof type.linksShown !== 'function'))
    throw new TypeError(`The ${name} link provider needs links and linksShown`)
  const { exportSelection } = type
  if (exportSelection !== undefined && (office || typeof exportSelection !== 'function'))
    throw new TypeError('A selection exporter needs a write-only provider')
  const noOffice = (): Refusal => refuse('unsupported', `A ${name} has no Office file provider`)
  const capabilities = Object.freeze({
    office,
    pages: type.pages !== undefined,
    view: type.seen !== undefined,
    links,
    citations: type.cites !== undefined,
    values: type.valueAt !== undefined,
  })
  const open = (snapshot: Uint8Array): OpenFile => serving(new OpenArtifact<Reader, Writer>(type.core, snapshot))
  const serving = (file: OpenArtifact<Reader, Writer>): OpenFile => {
    const { clientSnapshot, pdfBates, pdfViewport } = type,
      shownTo = (role: Role, cut?: PictureCutter): Reader =>
        role === 'editor' || role === 'owner'
          ? file.reader
          : new OpenArtifact<Reader, Writer>(type.core, type.snapshotFor(file.reader, role, cut)).reader,
      kept = new KeptMarks(() => type.marks(file.reader)),
      linkedFor = (role: Role): Reader => ((type.links?.(file.reader) ?? []).length === 0 ? file.reader : shownTo(role))
    return {
      type: type.name,
      ...(pdfBates === undefined ? {} : { pdfBates: () => pdfBates(file.reader) }),
      ...(pdfViewport === undefined ? {} : { pdfViewport: (request: Navigation) => pdfViewport(file.reader, request) }),
      checkEffects: (touches, principal) => type.core.authorize?.(file.reader, { kind: 'settled', touches }, principal),
      restrictions: () => {
        const rules = type.core.restrictions?.(file.reader)
        if (rules === undefined) return type.core.authorize === undefined ? undefined : 'unknown'
        return rules.length === 0 ? undefined : JSON.stringify(rules)
      },
      request: (edits, context, settle, guard) => kept.change(() => file.request(edits, context, settle, guard)),
      accept: (edits, settle, guard, from, startsFrom) =>
        kept.change(() => file.accept(edits, settle, guard, from, startsFrom)),
      replay: (recorded) => {
        kept.change(() => file.replay(recorded))
      },
      takeBack: (recorded) => {
        kept.change(() => file.takeBack(recorded))
      },
      clashes: (mine, theirs) => file.clashes(mine, theirs),
      settle: (context) => kept.change(() => file.settle(context)),
      settledWith: (unsettled, context) => kept.change(() => file.settledWith(unsettled, context)),
      save: () => file.save(),
      ...(exportSelection === undefined
        ? {}
        : { exportSelection: (selection: OfficeSelection) => exportSelection(file.reader, selection) }),
      writeOffice: ({ format, ...how }) => {
        if (how.delimited !== undefined)
          return format === 'csv' || format === 'tsv'
            ? (type.delimited?.write(file.reader, format, how.place, how.delimited) ??
                refuse('unsupported', 'The host does not support worksheet text settings'))
            : refuse('invalid', 'Choose CSV or TSV for text settings')
        if (format === 'doc' || format === 'odt' || format === 'rtf' || format === 'html') {
          const kind = format.toUpperCase()
          if (type.convert === undefined) return refuse('invalid', `Only a document can be downloaded as ${kind}`)
          return how.place === undefined
            ? type.convert(file.reader, format, how)
            : refuse('invalid', `A ${kind} copy holds the whole document. Leave out place`)
        }
        if (format === 'xls' || format === 'xlsb') {
          const writer = format === 'xls' ? 'writeXls' : 'writeXlsb'
          return (
            type[writer]?.(file.reader, how.copy, how.place) ??
            refuse('invalid', 'Only a workbook can be downloaded as ' + format.toUpperCase())
          )
        }
        if (format !== 'ods') return type.writeOffice?.(file.reader, { ...how, format }) ?? noOffice()
        if (how.place !== undefined) return refuse('invalid', 'ODS holds the whole workbook. Leave out place')
        return type.writeOds?.(file.reader, how.copy) ?? refuse('invalid', 'Only a workbook can be downloaded as ODS')
      },
      read: (ask) => type.read(file.reader, ask),
      searchEntries: () => type.searchEntries(file.reader),
      pages: (place, title, slides, now) =>
        type.pages?.(file.reader, place, title, slides, now) ??
        refuse('unsupported', `A ${type.name} has no page provider`),
      seen: (place) =>
        type.seen?.(file.reader, place) ?? refuse('unsupported', `A ${type.name} cannot be shown inside a chat yet`),
      placeOf: (address) => type.placeOf(file.reader, address),
      selectionAt: (address) => type.core.selections?.at(file.reader, address),
      selectionAddress: (place) => type.core.selections?.address(file.reader, place),
      selectionAfter: (place, recorded) => {
        const { selections } = type.core
        if (selections?.follow !== undefined) return selections.follow(file.reader, place, recorded)
        return selections?.address(file.reader, place) === undefined ? undefined : place
      },
      caretAfter: (place, recorded) => {
        const { selections } = type.core
        return selections?.follow === undefined ? place : selections.follow(file.reader, place, recorded)
      },
      shownAt: (place) => type.shownAt(file.reader, place),
      valueAt: (address) => type.valueAt?.(file.reader, address),
      markOf: (place) => kept.now()(place),
      marks: kept.now,
      links: (role = 'owner') => type.links?.(linkedFor(role)) ?? [],
      linksShown: (role, place) => type.linksShown?.(linkedFor(role), place) ?? [],
      cites: (role = 'owner') => type.cites?.(shownTo(role)) ?? [],
      leftAsItWas: (edits) => type.leftAsItWas?.(file.reader, edits) ?? [],
      changed: (recorded, asked) => type.changed(file.reader, recorded, asked),
      differences: (after) => type.differences(file.reader, new OpenArtifact<Reader, Writer>(type.core, after).reader),
      guarded: () => type.guarded(file.reader),
      copy: (of) => type.copy(file.reader, of),
      ...(clientSnapshot === undefined ? {} : { clientSnapshot: (role: Role) => clientSnapshot(file.reader, role) }),
      snapshotFor: (role, cut, title, editingAs) => type.snapshotFor(file.reader, role, cut, title, editingAs),
      shownTo,
      changeFor: (recorded, role) => type.changeFor(recorded, role, file.reader),
      inNewestShape: (change) => newestOf(type.core.inNewestShape, change),
      signedBy: (edits) => type.signedBy?.(edits) ?? [],
      contentIn: (place) => type.contentIn?.(file.reader, place) ?? new Map<Place, string>(),
      cellsWritten: (edit) => type.cellsWritten?.(file.reader, edit) ?? [],
      halvesOf: (edit) => type.halvesOf?.(file.reader, edit),
      whatIsLeft: (edit) => type.whatIsLeft?.(file.reader, edit),
      overWhatIsThere: (edit) => type.overWhatIsThere?.(file.reader, edit),
      without: (lost, now) => {
        const copy = open(file.save())
        let n = 0
        const done = copy.accept(
          type.withoutNumbers(file.reader, lost, {
            ids: { next: () => `lost${++n}` },
            author: '',
            now,
            linked: () => undefined,
            upload: () => undefined,
          }),
          { now, fresh: 'no' },
          {},
          'projection',
        )
        if ('refusal' in done) throw new Error(`Lost numbers could not be hidden: ${done.refusal.message}`)
        return copy
      },
      close: () => {
        kept.forget()
        file.close()
      },
    }
  }
  return Object.freeze({
    ...(type.formulas === undefined ? {} : { formulas: type.formulas }),
    name: type.name,
    common: type.common,
    capabilities,
    endings: type.endings ?? [],
    ...(type.comparing ? { comparing: type.comparing } : {}),
    readOffice: (bytes: Uint8Array, name: string, settings?: DelimitedInput) =>
      settings === undefined
        ? (type.readOffice?.(bytes, name) ?? noOffice())
        : (type.delimited?.read(bytes, name, settings) ??
          refuse('unsupported', 'The host does not support worksheet text settings')),
    cameBack: type.cameBack,
    wentIn: type.wentIn ?? (() => undefined),
    trail: type.trail ?? (() => (at: Place) => ({ at, hasMoved: false })),
    open,
    opening: function* (snapshot: Uint8Array): Steps<OpenFile> {
      return serving(yield* OpenArtifact.opening<Reader, Writer>(type.core, snapshot))
    },
    weighs: type.weighs ?? weightOf,
    edits: type.core.edits.map((e) => ({
      name: e.name,
      version: e.version,
      says: e.says,
      role: e.role,
      refuses: e.refuses,
      input: e.input,
      example: readyToSend(e.name, e.example),
      isSaid: e.role !== 'owner',
    })),
    records: [...type.core.edits, ...type.core.inverses].flatMap((s) =>
      [s, ...s.older].map((o) => `${s.name} ${o.version}`),
    ),
    empty: (title: string) => type.core.empty(title),
  })
}
export const saying = (types: readonly Served[], isSaid: (type: string, edit: string) => boolean): readonly Served[] =>
  types.map((t) => ({
    ...t,
    edits: t.edits.map((e) => ({ ...e, isSaid: e.role !== 'owner' && isSaid(t.name, e.name) })),
  }))
const readyToSend = (edit: string, example: unknown): unknown => ({
  edit,
  ...(typeof example === 'object' ? example : {}),
})
export function registryOf(types: readonly Served[]): Registry {
  const registry = new Map<string, Served>()
  for (const type of types) {
    if (registry.has(type.name)) throw new TypeError(`Two providers are registered for ${type.name}`)
    registry.set(type.name, type)
  }
  return registry
}
