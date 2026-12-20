import { slideImages } from './slide-images.ts'
import type { SlideOutput } from '@office/core'
import { isRefusal, placeFrom, refuse, type ArtifactId, type CameBack, type Place, type Refusal, type Role, type Recorded, type SettleContext, type StoredEdit, type Unsettled } from '@office/core'
import type { Cut, GridCell, Pages, PictureCutter, SeenPart } from '@office/draw'
import { faultsOfFile, isSigned, withoutSignature, type Fault } from '@office/ooxml'
import { freshId, printOfContent } from '../store/together/transaction.ts'
import { unpacked } from './held.ts'
import type { OpenFile, Registry } from './open-file.ts'
import { marksIn, placedIn, type Placed } from './placed-marks.ts'
import { isPdf, pagesOfPdf } from './pdf-pages.ts'
import { whoWrote, type Looked, type Sought, type Written as WrittenChange } from './who-wrote.ts'
import type { CitedFile, Copy, Difference, PlacedLink, ReadAsk, ReadPart, SearchEntry, Written } from './served-type.ts'

export interface Paper { readonly name: string; readonly title: string; readonly type: string; readonly from: number; readonly revision: number; readonly snapshot: Uint8Array; readonly changes: readonly Uint8Array[]; readonly lost?: readonly string[] }
export interface PrintedEntry extends SearchEntry { readonly print: string }
export interface Begun { readonly snapshot: Uint8Array; readonly notes: readonly string[]; readonly entries: readonly PrintedEntry[]; readonly links: readonly PlacedLink[]; readonly cites: readonly CitedFile[]; readonly signed: boolean }
export type Beginning =
  | { readonly kind: 'empty'; readonly title: string }
  | { readonly kind: 'office'; readonly bytes: Uint8Array; readonly name: string }
  | { readonly kind: 'copy'; readonly of: Paper; readonly role: Role; readonly from: ArtifactId; readonly title: string }
interface WithLinks { readonly links: readonly PlacedLink[] }
export interface Picture extends WithLinks { readonly bytes: Uint8Array; readonly notExact: readonly string[]; readonly pages: number; readonly marks: Readonly<Record<string, string>> }
type Told<Part> = Part extends SeenPart ? Omit<Part, 'page' | 'media'> : never
export interface PartSeen extends WithLinks { readonly view: Told<SeenPart> & { readonly drawing: string; readonly width: number; readonly height: number; readonly notExact?: readonly string[] }; readonly marks: Readonly<Record<string, string>> }
export interface PartRead extends WithLinks { readonly part: ReadPart }
interface Task<Takes, Gives> { readonly takes: Takes; readonly gives: Gives }
export interface Tasks {
  readonly begin: Task<{ readonly type: string; readonly from: Beginning; readonly now: string }, Begun>
  readonly save: Task<{ readonly of: Paper }, Uint8Array>
  readonly send: Task<{ readonly of: Paper; readonly role: Role }, Uint8Array>
  readonly read: Task<{ readonly of: Paper; readonly ask: ReadAsk }, PartRead>
  readonly compare: Task<{ readonly before: Paper; readonly after: Paper }, readonly Difference[]>
  readonly links: Task<{ readonly of: Paper; readonly shown?: { readonly role: Role; readonly place: string | undefined } }, readonly PlacedLink[]>
  readonly cites: Task<{ readonly of: Paper; readonly role: Role }, readonly string[]>
  readonly whoWrote: Task<{ readonly of: Paper; readonly left: readonly Sought[]; readonly undone: readonly string[]; readonly newestFirst: readonly WrittenChange[] }, Looked>
  readonly entries: Task<{ readonly of: Paper }, readonly PrintedEntry[]>
  readonly marks: Task<{ readonly of: Paper; readonly places: readonly string[] }, Readonly<Record<string, Placed>>>
  readonly write: Task<{ readonly of: Paper; readonly how: { readonly copy: Copy; readonly format: 'office' | 'csv'; readonly place: string | undefined } }, Written & WithLinks & { readonly faults: readonly Fault[] }>
  readonly pdf: Task<{ readonly slides?: SlideOutput | undefined; readonly of: Paper; readonly place: string | undefined; readonly role: Role }, WithLinks & { readonly bytes: Uint8Array; readonly notExact: readonly string[] }>
  readonly picture: Task<{ readonly slides?: SlideOutput | undefined; readonly of: Paper; readonly place: string | undefined; readonly index: number; readonly role: Role; readonly image?: { readonly format: 'png' | 'jpeg'; readonly width: number | undefined } | undefined }, Picture>
  readonly view: Task<{ readonly of: Paper; readonly place: string | undefined; readonly role: Role }, PartSeen>
  readonly calculate: Task<{ readonly of: Paper; readonly unsettled: Unsettled; readonly settle: SettleContext }, Recorded>
  readonly goBack: Task<{ readonly of: Paper; readonly edits: readonly StoredEdit[]; readonly startsFrom: readonly unknown[]; readonly settle: SettleContext }, Recorded>
  readonly comeBack: Task<{ readonly of: Paper; readonly gave: Uint8Array; readonly came: Uint8Array; readonly name: string; readonly now: string; readonly who: { readonly person: string; readonly isOwner: boolean } }, CameBack>
  readonly cut: Task<{ readonly pictures: readonly { readonly picture: Uint8Array; readonly cut: Cut }[] }, readonly (Uint8Array | undefined)[]>
  readonly countPages: Task<{ readonly bytes: Uint8Array; readonly name: string }, number | null>
}
export type TaskName = keyof Tasks
export type Asked<K extends TaskName = TaskName> = { readonly [P in K]: { readonly name: P; readonly takes: Tasks[P]['takes'] } }[K]
export interface Workshop {
  readonly run: <K extends TaskName>(name: K, takes: Tasks[K]['takes'], whose: readonly string[]) => Promise<Tasks[K]['gives'] | Refusal>
  readonly close: () => Promise<void>
}
export interface Painter {
  readonly still?: (pages: Pages, index: number, image: { readonly format: 'png' | 'jpeg'; readonly width: number | undefined }) => Promise<{ readonly bytes: Uint8Array; readonly notExact: readonly string[] } | Refusal>
  readonly cut?: (bytes: Uint8Array, cut: Cut) => Promise<Uint8Array | undefined>
  readonly picture: (pages: Pages, index: number) => Promise<{ readonly bytes: Uint8Array; readonly notExact: readonly string[] } | Refusal>
  readonly pdf: (pages: Pages, title: string) => Promise<{ readonly bytes: Uint8Array; readonly notExact: readonly string[] } | Refusal>
  readonly forChat: (pages: Pages) => Promise<{ readonly drawing: string; readonly notExact: readonly string[] } | Refusal>
}

type Done<T> = T | Refusal | Promise<T | Refusal>
type Hands = { readonly [K in TaskName]: (takes: Tasks[K]['takes']) => Done<Tasks[K]['gives']> }
const keptOpen = 2, shownAtMost = 500
export const printed = (entries: readonly SearchEntry[]): readonly PrintedEntry[] => entries.map((e) => ({ ...e, print: printOfContent(e) }))
const mayChange = (role: Role): boolean => role === 'editor' || role === 'owner'
const onlyShown = ({ at, shown, across, down }: GridCell): GridCell => ({ at, shown, ...(across === undefined ? {} : { across }), ...(down === undefined ? {} : { down }) })
function placesSeen(file: OpenFile, seen: SeenPart): readonly Place[] {
  const names = seen.kind === 'page' ? [seen.place, ...seen.spots.map((s) => s.id)] : [seen.place, ...seen.grid.cells.filter((c) => c.shown !== '' || c.value !== undefined).map((c) => `${seen.grid.sheet}!${c.at}`)]
  return names.flatMap((name) => file.placeOf(name) ?? [])
}
const noPictures = (): Refusal => refuse('unsupported', 'This server cannot make pictures or PDFs. Read the content instead')

export class Workbench {
  readonly #types: Registry
  readonly #painter: Painter | undefined
  readonly #report: (error: unknown) => void
  readonly #open = new Map<string, { readonly at: number; readonly file: OpenFile }>()
  #without: { readonly key: string; readonly file: OpenFile } | undefined
  #drawnFor: { readonly key: string; readonly file: OpenFile } | undefined
  readonly #hands: Hands = {
    begin: ({ type, from, now }) => this.#begin(type, from, now),
    save: ({ of }) => this.#opened(of).save(),
    send: ({ of, role }) => this.#withCuts((cut) => this.#opened(of).snapshotFor(role, cut, of.title)),
    read: ({ of, ask }) => {
      const file = this.#opened(of), part = this.#shown(of).read(ask)
      return isRefusal(part) ? part : { part: { ...part, marks: new Map(Object.entries(marksIn(file, part.marks.keys())).map(([place, mark]) => [placeFrom(place), mark])) }, links: file.linksShown(ask.role, ask.place) }
    },
    links: ({ of, shown }) => (shown === undefined ? this.#opened(of).links() : this.#opened(of).linksShown(shown.role, shown.place)),
    cites: ({ of, role }) => this.#opened(of).cites(role).flatMap((c) => (c.shownAt === undefined ? [] : [c.file])),
    whoWrote: ({ of, newestFirst, ...rest }) => whoWrote(this.#opened(of), this.#type(of.type).trail, rest, newestFirst),
    calculate: ({ of, unsettled, settle }) => {
      const { edits, undo, touched } = unsettled, { after, before, count, meant = [] } = this.#opened(of).settledWith(unsettled, settle)
      return { edits, undo, touched: [...touched, ...meant], results: after, resultsBefore: before, moved: count }
    },
    goBack: ({ of, edits, startsFrom, settle }) => { const file = this.#opened(of), made = file.accept(edits, settle, {}, 'undo', startsFrom); if ('refusal' in made) return made.refusal; file.takeBack(made); return made },
    compare: ({ before, after }) => { const { save } = this.#opened(after), bytes = save(); return this.#opened(before).differences(bytes) },
    entries: ({ of }) => printed(this.#shown(of).searchEntries()),
    marks: ({ of, places }) => placedIn(this.#opened(of), places),
    write: async ({ of, how }) => {
      const made = await this.#withCuts((cut) => this.#shown(of).writeOffice({ ...how, cut, title: of.title }))
      if (isRefusal(made) || how.format !== 'office') return isRefusal(made) ? made : { ...made, links: this.#opened(of).linksShown('viewer', how.place), faults: [] }
      const bytes = withoutSignature(made.bytes)
      return { ...made, bytes, links: this.#opened(of).linksShown('viewer', how.place), faults: faultsOfFile(bytes) }
    },
    pdf: async ({ of, place, role, slides }) => {
      const pages = (await this.#asSeenBy(of, role)).pages(place, of.title, slides)
      if (isRefusal(pages)) return pages
      const made = await this.#painter?.pdf(pages, of.title) ?? noPictures()
      return isRefusal(made) ? made : { bytes: made.bytes, notExact: made.notExact, links: this.#opened(of).linksShown(role, place) }
    },
    picture: async ({ of, place, index, role, image, slides }) => {
      const file = this.#opened(of), shown = await this.#asSeenBy(of, role), pages = shown.pages(place, of.title, slides)
      if (isRefusal(pages)) return pages
      if (slides !== undefined && image !== undefined) {
        const render = this.#painter?.still
        if (render === undefined) return noPictures()
        const packed = await slideImages(pages, image.format, (i) => render(pages, i, image))
        return isRefusal(packed) ? packed : { ...packed, pages: pages.count, marks: {}, links: file.linksShown(role, place) }
      }
      const made = image === undefined ? await this.#painter?.picture(pages, index) ?? noPictures() : await this.#painter?.still?.(pages, index, image) ?? refuse('unsupported', 'This renderer does not offer custom image exports')
      if (isRefusal(made)) return made
      const read = shown.read({ what: 'content', place, after: undefined, limit: shownAtMost, role })
      return { bytes: made.bytes, notExact: made.notExact, pages: pages.count, marks: isRefusal(read) ? {} : marksIn(file, read.marks.keys()), links: file.linksShown(role, place) }
    },
    view: async ({ of, place, role }) => {
      const file = this.#opened(of), seen = (await this.#asSeenBy(of, role)).seen(place)
      if (isRefusal(seen)) return seen
      const { page, media, ...part } = seen, made = await this.#painter?.forChat({ count: 1, page: (i) => (i === 0 ? page : undefined), media }) ?? noPictures()
      if (isRefusal(made)) return made
      const told = part.kind === 'grid' && !mayChange(role) ? { ...part, grid: { ...part.grid, cells: part.grid.cells.map(onlyShown) } } : part
      return { view: { ...told, drawing: made.drawing, width: page.width, height: page.height, ...(made.notExact.length === 0 ? {} : { notExact: made.notExact }) }, marks: marksIn(file, placesSeen(file, seen)), links: file.linksShown(role, seen.place) }
    },
    comeBack: ({ of, ...how }) => this.#readable(() => this.#type(of.type).cameBack?.({ ...how, mine: this.#opened(of).save(), ids: { next: () => freshId('x').slice(2) } }) ?? refuse('unsupported', `A ${of.type} cannot come back from another program yet`)),
    cut: async ({ pictures }) => {
      const made: (Uint8Array | undefined)[] = []
      for (const { picture, cut } of pictures) made.push(await this.#painter?.cut?.(picture, cut))
      return made
    },
    countPages: ({ bytes, name }) => { const pages = isPdf(bytes) ? pagesOfPdf(bytes) : refuse('unsupported', `"${name}" is not a PDF. Make a file of it with create, and cite that one`); return isRefusal(pages) && isPdf(bytes) ? null : pages },
  }
  constructor(types: Registry, painter: Painter | undefined, report: (error: unknown) => void) { this.#types = types; this.#painter = painter; this.#report = report }

  async carryOut<K extends TaskName>({ name, takes }: { readonly name: K; readonly takes: Tasks[K]['takes'] }): Promise<Tasks[K]['gives'] | Refusal> { return this.#hands[name](takes) }

  async #withCuts<T>(make: (cut: PictureCutter) => T): Promise<T> {
    const painter = this.#painter, made = new Map<Uint8Array, Map<string, Uint8Array | undefined>>(), asked: (readonly [Uint8Array, Cut, string])[] = []
    const first = make((bytes, cut) => { asked.push([bytes, cut, JSON.stringify(cut)]); return undefined })
    if (asked.length === 0 || painter?.cut === undefined) return first
    for (const [bytes, cut, key] of asked) { const its = made.get(bytes) ?? new Map<string, Uint8Array | undefined>(); if (!its.has(key)) its.set(key, await painter.cut(bytes, cut)); made.set(bytes, its) }
    return make((bytes, cut) => made.get(bytes)?.get(JSON.stringify(cut)))
  }
  #type(name: string) {
    const type = this.#types.get(name)
    if (type === undefined) throw new Error(`Nobody has joined the type ${name} to this server`)
    return type
  }
  #opened({ name, type, from, snapshot, changes }: Paper): OpenFile {
    const had = this.#open.get(name), wanted = from + changes.length, its = had !== undefined && had.at >= from && had.at <= wanted ? had : { at: from, file: this.#type(type).open(snapshot) }
    this.#open.delete(name)
    for (const change of changes.slice(its.at - from)) its.file.replay(unpacked(change))
    this.#open.set(name, { at: wanted, file: its.file })
    for (const oldest of this.#open.keys()) { if (this.#open.size <= keptOpen) break; this.#open.delete(oldest) }
    return its.file
  }
  #shown(of: Paper): OpenFile {
    const { name, lost = [] } = of, file = this.#opened(of), key = `${name} ${of.revision} ${lost.join(' ')}`
    if (lost.length === 0) return file
    if (this.#without?.key !== key) this.#without = { key, file: file.without(new Set(lost), new Date().toISOString().slice(0, 19)) }
    return this.#without.file
  }
  async #asSeenBy(of: Paper, role: Role): Promise<OpenFile> {
    const shown = this.#shown(of), key = JSON.stringify([role, of.name, of.revision, of.title, of.lost ?? []])
    if (mayChange(role)) return shown
    if (this.#drawnFor?.key !== key) this.#drawnFor = { key, file: this.#type(of.type).open(await this.#withCuts((cut) => shown.snapshotFor(role, cut, of.title))) }
    return this.#drawnFor.file
  }
  async #begin(name: string, from: Beginning, now: string): Promise<Begun | Refusal> {
    const type = this.#type(name), content = from.kind === 'empty' ? { snapshot: type.empty(from.title), notes: [] } : from.kind === 'copy' ? { snapshot: await this.#withCuts((cut) => this.#opened(from.of).copy({ role: from.role, from: from.from, cut, title: from.title })), notes: [] } : this.#read(name, from)
    if (isRefusal(content)) return content
    const file = type.open(content.snapshot), signed = from.kind === 'office' && isSigned(from.bytes)
    if (!signed) file.settle({ now, fresh: 'day' })
    return { snapshot: file.save(), notes: content.notes, entries: printed(file.searchEntries()), links: file.links(), cites: file.cites(), signed }
  }
  #read(type: string, { bytes, name }: Extract<Beginning, { readonly kind: 'office' }>): { readonly snapshot: Uint8Array; readonly notes: readonly string[] } | Refusal { return this.#readable(() => this.#type(type).readOffice(bytes, name)) }
  #readable<T>(read: () => T): T | Refusal {
    try { return read() } catch (error) {
      const report = this.#report
      report(error)
      return refuse('invalid', 'We could not read this file. It may be damaged. Open it in the program that made it, save it again, and send that')
    }
  }
}
export const onTheSpot = (bench: Workbench): Workshop => ({ run: (name, takes) => bench.carryOut({ name, takes }), close: () => Promise.resolve() })
