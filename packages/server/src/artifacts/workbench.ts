import { promisedPicture } from '../promises/painting.ts'
import { Effect } from 'effect'
import { mergeFiles } from './merge-files.ts'
import { pdfFiles } from './pdf-files.ts'
import { isRefusal, placeFrom, refuse, type Place, type Refusal, type Role } from '@office/core'
import type { Cut, GridCell, PictureCutter, SeenPart } from '@office/draw'
import { faultsOfFile, isSigned, withoutSignature } from '@office/ooxml'
import { freshId, printOfContent } from '../store/together/transaction.ts'
import { boundPrincipal } from './bound-editor.ts'
import { unpacked } from './held.ts'
import type { OpenFile } from './open-file.ts'
import type { Registry } from './registry.ts'
import { marksIn, placedIn } from './placed-marks.ts'
import { isPdf, pagesOfPdf } from './pdf-pages.ts'
import { signaturesInWords } from '../signatures/signatures.ts'
import { pastCell } from './past-cell.ts'
import { whoWrote } from './who-wrote.ts'
import { passwordNeeded, withPassword } from './office-password.ts'
import { slideImages } from './slide-images.ts'
import type { SearchEntry } from './served-type.ts'
import type { Beginning, Begun, Painter, Paper, PrintedEntry, TaskName, Tasks, Workshop } from './file-tasks.ts'
export type {
  Paper,
  PrintedEntry,
  Begun,
  Beginning,
  Picture,
  PartSeen,
  PartRead,
  Tasks,
  TaskName,
  Asked,
  Workshop,
  Painter,
} from './file-tasks.ts'
type Hands = { readonly [K in TaskName]: (takes: Tasks[K]['takes']) => Effect.Effect<Tasks[K]['gives'] | Refusal> }
const keptOpen = 2,
  shownAtMost = 500
export const printed = (entries: readonly SearchEntry[]): readonly PrintedEntry[] =>
  entries.map((e) => ({ ...e, print: printOfContent(e) }))
const mayChange = (role: Role): boolean => role === 'editor' || role === 'owner'
const onlyShown = ({ at, shown, across, down }: GridCell): GridCell => ({
  at,
  shown,
  ...(across === undefined ? {} : { across }),
  ...(down === undefined ? {} : { down }),
})
function placesSeen(file: OpenFile, seen: SeenPart): readonly Place[] {
  const names =
    seen.kind === 'page'
      ? [seen.place, ...seen.spots.map((s) => s.id)]
      : [
          seen.place,
          ...seen.grid.cells
            .filter((c) => c.shown !== '' || c.value !== undefined)
            .map((c) => `${seen.grid.sheet}!${c.at}`),
        ]
  return names.flatMap((name) => file.placeOf(name) ?? [])
}
const notComparable = (): Refusal => refuse('unsupported', 'Two files of this kind cannot be compared')
const noPictures = (): Refusal =>
  refuse('unsupported', 'This server cannot make pictures or PDFs. Read the content instead')

const largeFile = 4_000_000
export class Workbench {
  readonly #types: Registry
  readonly #painter: Painter | undefined
  readonly #report: (error: unknown) => void
  readonly #tidy: () => void
  readonly #open = new Map<string, { readonly at: number; readonly file: OpenFile }>()
  #without: { readonly key: string; readonly file: OpenFile } | undefined
  #drawnFor: { readonly key: string; readonly file: OpenFile } | undefined
  readonly #hands: Hands = {
    begin: ({ type, from, now }) => this.#begin(type, from, now),
    save: ({ of }) => Effect.sync(() => this.#opened(of).save()),
    pdfFiles: (input) =>
      Effect.sync(() => pdfFiles(input, (paper) => this.#opened(paper).save(), this.#type('pdf').pdfCopies)),
    mergeFiles: (input) =>
      mergeFiles(input, this.#shown(input.of), {
        open: (snapshot) => this.#type(input.of.type).open(snapshot),
        withCuts: (run) => this.#withCuts(run),
      }),
    send: ({ of, role, editingAs }) =>
      Effect.gen({ self: this }, function* () {
        const file = this.#opened(of)
        return (
          file.clientSnapshot?.(role) ??
          (yield* this.#withCuts((cut) => file.snapshotFor(role, cut, of.title, editingAs)))
        )
      }),
    read: ({ of, ask }) =>
      Effect.sync(() => {
        const file = this.#opened(of),
          part = this.#shown(of).read(ask)
        return isRefusal(part)
          ? part
          : {
              part: {
                ...part,
                marks: new Map(
                  Object.entries(marksIn(file, part.marks.keys())).map(([place, mark]) => [placeFrom(place), mark]),
                ),
              },
              links: file.linksShown(ask.role, ask.place),
            }
      }),
    links: ({ of, shown }) =>
      Effect.sync(() =>
        shown === undefined ? this.#opened(of).links() : this.#opened(of).linksShown(shown.role, shown.place),
      ),
    cites: ({ of, role }) =>
      Effect.sync(() =>
        this.#opened(of)
          .cites(role)
          .flatMap((c) => (c.shownAt === undefined ? [] : [c.file])),
      ),
    cellHistory: (window) => Effect.sync(() => pastCell(this.#type(window.of.type), window)),
    whoWrote: ({ of, newestFirst, ...rest }) =>
      Effect.sync(() => whoWrote(this.#opened(of), this.#type(of.type).trail, rest, newestFirst)),
    calculate: ({ of, unsettled, settle }) =>
      Effect.sync(() => {
        const { edits, undo, touched } = unsettled,
          { after, before, count, meant = [] } = this.#opened(of).settledWith(unsettled, settle)
        return {
          meant,
          recorded: {
            edits,
            undo,
            touched: [...touched, ...meant],
            results: after,
            resultsBefore: before,
            moved: count,
          },
        }
      }),
    goBack: ({ of, edits, startsFrom, settle, editor }) =>
      Effect.sync(() => {
        const file = this.#opened(of),
          made = file.accept(edits, settle, { principal: boundPrincipal(editor) }, 'undo', startsFrom)
        if ('refusal' in made) return made.refusal
        file.takeBack(made)
        return made
      }),
    compare: ({ before, after }) =>
      Effect.sync(() => {
        const { save } = this.#opened(after),
          bytes = save()
        return this.#opened(before).differences(bytes)
      }),
    compareFiles: ({ left, right, categories }) =>
      Effect.sync(
        () =>
          this.#comparing(left.type)?.between(this.#opened(left).save(), this.#opened(right).save(), categories) ??
          notComparable(),
      ),
    entries: ({ of }) => Effect.sync(() => printed(this.#shown(of).searchEntries())),
    marks: ({ of, places }) => Effect.sync(() => placedIn(this.#opened(of), places)),
    write: ({ of, how }) =>
      Effect.gen({ self: this }, function* () {
        const made = yield* this.#written(of, how)
        if (isRefusal(made) || how.format !== 'office') return made
        const bytes = withoutSignature(made.bytes)
        if (bytes.length > largeFile) this.#makeRoom()
        return { ...made, bytes, faults: faultsOfFile(bytes) }
      }),
    pdf: ({ of, place, role, slides, now, made: at }) =>
      Effect.gen({ self: this }, function* () {
        const shown = yield* this.#asSeenBy(of, role)
        if (shown.type === 'pdf' && place === undefined && mayChange(role))
          return { bytes: shown.save(), notExact: [], links: [] }
        const pages = shown.pages(place, of.title, slides, now)
        if (isRefusal(pages)) return pages
        const made = this.#painter === undefined ? noPictures() : yield* this.#painter.pdf(pages, of.title, at)
        return isRefusal(made)
          ? made
          : { bytes: made.bytes, notExact: made.notExact, links: this.#opened(of).linksShown(role, place) }
      }),
    picture: ({ of, place, index, role, image, slides, now }) =>
      Effect.gen({ self: this }, function* () {
        const file = this.#opened(of),
          shown = yield* this.#asSeenBy(of, role),
          pages = shown.pages(place, of.title, slides, now)
        if (isRefusal(pages)) return pages
        if (slides !== undefined && image !== undefined) {
          const render = this.#painter?.still
          if (render === undefined) return noPictures()
          const packed = yield* slideImages(pages, image.format, (i) => render(pages, i, image))
          return isRefusal(packed)
            ? packed
            : { ...packed, pages: pages.count, marks: {}, links: file.linksShown(role, place) }
        }
        const made =
          image === undefined
            ? this.#painter === undefined
              ? noPictures()
              : yield* this.#painter.picture(pages, index)
            : this.#painter?.still === undefined
              ? refuse('unsupported', 'This renderer does not offer custom image exports')
              : yield* this.#painter.still(pages, index, image)
        if (isRefusal(made)) return made
        const read = shown.read({ what: 'content', place, after: undefined, limit: shownAtMost, role })
        return {
          bytes: made.bytes,
          notExact: made.notExact,
          pages: pages.count,
          marks: isRefusal(read) ? {} : marksIn(file, read.marks.keys()),
          links: file.linksShown(role, place),
        }
      }),
    view: ({ of, place, role }) =>
      Effect.gen({ self: this }, function* () {
        const file = this.#opened(of),
          seen = (yield* this.#asSeenBy(of, role)).seen(place)
        if (isRefusal(seen)) return seen
        const { page, media, ...part } = seen,
          made =
            this.#painter === undefined
              ? noPictures()
              : yield* this.#painter.forChat({ count: 1, page: (i) => (i === 0 ? page : undefined), media })
        if (isRefusal(made)) return made
        const told =
          part.kind === 'grid' && !mayChange(role)
            ? { ...part, grid: { ...part.grid, cells: part.grid.cells.map(onlyShown) } }
            : part
        return {
          view: {
            ...told,
            drawing: made.drawing,
            width: page.width,
            height: page.height,
            ...(made.notExact.length === 0 ? {} : { notExact: made.notExact }),
          },
          marks: marksIn(file, placesSeen(file, seen)),
          links: file.linksShown(role, seen.place),
        }
      }),
    comeBack: ({ of, ...how }) =>
      Effect.sync(
        () =>
          passwordNeeded(how.came) ??
          this.#readable(
            () =>
              this.#type(of.type).cameBack?.({
                ...how,
                mine: this.#opened(of).save(),
                ids: { next: () => freshId('x').slice(2) },
              }) ?? refuse('unsupported', `A ${of.type} cannot come back from another program yet`),
          ),
      ),
    cut: ({ pictures }) =>
      Effect.gen({ self: this }, function* () {
        const made: (Uint8Array | undefined)[] = []
        for (const { picture, cut } of pictures)
          made.push(this.#painter?.cut === undefined ? undefined : yield* this.#painter.cut(picture, cut))
        return made
      }),
    password: withPassword,
    signatures: ({ bytes }) => Effect.sync(() => signaturesInWords(bytes)),
    countPages: ({ bytes, name }) =>
      Effect.sync(() => {
        const pages = isPdf(bytes)
          ? pagesOfPdf(bytes)
          : refuse('unsupported', `"${name}" is not a PDF. Make a file of it with create, and cite that one`)
        return isRefusal(pages) && isPdf(bytes) ? null : pages
      }),
  }
  constructor(types: Registry, painter: Painter | undefined, report: (error: unknown) => void, tidy = () => {}) {
    this.#tidy = tidy
    this.#types = types
    this.#painter = painter
    this.#report = report
  }

  carryOut<K extends TaskName>({
    name,
    takes,
  }: {
    readonly name: K
    readonly takes: Tasks[K]['takes']
  }): Effect.Effect<Tasks[K]['gives'] | Refusal> {
    return Effect.suspend(() => this.#hands[name](takes))
  }

  #withCuts<T>(make: (cut: PictureCutter) => T): Effect.Effect<T> {
    return Effect.gen({ self: this }, function* () {
      const painter = this.#painter,
        made = new Map<Uint8Array, Map<string, Uint8Array | undefined>>(),
        asked: (readonly [Uint8Array, Cut, string])[] = []
      const first = make((bytes, cut) => {
        asked.push([bytes, cut, JSON.stringify(cut)])
        return undefined
      })
      if (asked.length === 0 || painter?.cut === undefined) return first
      for (const [bytes, cut, key] of asked) {
        const its = made.get(bytes) ?? new Map<string, Uint8Array | undefined>()
        if (!its.has(key)) its.set(key, yield* painter.cut(bytes, cut))
        made.set(bytes, its)
      }
      return make((bytes, cut) => made.get(bytes)?.get(JSON.stringify(cut)))
    })
  }
  #type(name: string) {
    const type = this.#types.get(name)
    if (type === undefined) throw new Error(`Nobody has joined the type ${name} to this server`)
    return type
  }
  #written(of: Paper, how: Tasks['write']['takes']['how']): Effect.Effect<Tasks['write']['gives'] | Refusal> {
    return Effect.gen({ self: this }, function* () {
      const file = this.#shown(of),
        painter = this.#painter,
        made =
          how.format === 'office' && how.place !== undefined && file.exportSelection !== undefined
            ? yield* file.exportSelection({
                copy: how.copy,
                title: of.title,
                place: how.place,
                ...(painter?.fonts === undefined
                  ? {}
                  : {
                      renderer: {
                        fonts: painter.fonts,
                        picture: promisedPicture(painter),
                      },
                    }),
              })
            : yield* this.#withCuts((cut) => file.writeOffice({ ...how, cut, title: of.title, tidy: this.#tidy }))
      return isRefusal(made) ? made : { ...made, links: this.#opened(of).linksShown('viewer', how.place), faults: [] }
    })
  }
  #makeRoom(): void {
    this.#open.clear()
    this.#without = undefined
    this.#drawnFor = undefined
    this.#tidy()
  }
  #opened({ name, type, from, snapshot, changes }: Paper): OpenFile {
    const had = this.#open.get(name)
    if (had === undefined && snapshot.length > largeFile) this.#makeRoom()
    const wanted = from + changes.length,
      its =
        had !== undefined && had.at >= from && had.at <= wanted
          ? had
          : { at: from, file: this.#type(type).open(snapshot) }
    this.#open.delete(name)
    for (const change of changes.slice(its.at - from)) its.file.replay(unpacked(change))
    this.#open.set(name, { at: wanted, file: its.file })
    for (const oldest of this.#open.keys()) {
      if (this.#open.size <= keptOpen) break
      this.#open.delete(oldest)
    }
    return its.file
  }
  #shown(of: Paper): OpenFile {
    const { name, lost = [] } = of,
      file = this.#opened(of),
      key = `${name} ${of.revision} ${lost.join(' ')}`
    if (lost.length === 0) return file
    if (this.#without?.key !== key)
      this.#without = { key, file: file.without(new Set(lost), new Date().toISOString().slice(0, 19)) }
    return this.#without.file
  }
  #asSeenBy(of: Paper, role: Role): Effect.Effect<OpenFile> {
    return Effect.gen({ self: this }, function* () {
      const shown = this.#shown(of),
        key = JSON.stringify([role, of.name, of.revision, of.title, of.lost ?? []])
      if (mayChange(role)) return shown
      if (this.#drawnFor?.key !== key)
        this.#drawnFor = {
          key,
          file: this.#type(of.type).open(yield* this.#withCuts((cut) => shown.snapshotFor(role, cut, of.title))),
        }
      return this.#drawnFor.file
    })
  }
  #begin(name: string, from: Beginning, now: string): Effect.Effect<Begun | Refusal> {
    return Effect.gen({ self: this }, function* () {
      const copied = from.kind === 'copy' ? [from.of] : from.kind === 'compared' ? [from.left, from.right] : []
      if (copied.some((of) => this.#opened(of).restrictions() !== undefined))
        return refuse('not_allowed', 'Remove active editing restrictions before making a copy')
      const type = this.#type(name),
        content =
          from.kind === 'empty'
            ? { snapshot: type.empty(from.title), notes: [] }
            : from.kind === 'copy'
              ? {
                  snapshot: yield* this.#withCuts((cut) =>
                    this.#opened(from.of).copy({
                      role: from.role,
                      from: from.from,
                      cut,
                      title: from.title,
                    }),
                  ),
                  notes: [],
                }
              : from.kind === 'compared'
                ? this.#compared(name, from, now)
                : this.#read(name, from)
      if (isRefusal(content)) return content
      if (isRefusal(content.snapshot)) return content.snapshot
      const file = type.open(content.snapshot),
        signed = from.kind === 'office' && isSigned(from.bytes)
      if (!signed) file.settle({ now, fresh: 'day' })
      return {
        ...(file.pdfBates === undefined ? {} : { pdfBates: file.pdfBates() }),
        snapshot: file.save(),
        notes: signed ? [...signaturesInWords(from.bytes), ...content.notes] : content.notes,
        entries: printed(file.searchEntries()),
        links: file.links(),
        cites: file.cites(),
        signed,
      }
    })
  }
  #comparing(name: string) {
    return this.#type(name).comparing
  }
  #compared(name: string, from: Extract<Beginning, { readonly kind: 'compared' }>, now: string) {
    const left = this.#opened(from.left).save(),
      right = this.#opened(from.right).copy({ role: 'editor', from: from.from, title: from.title })
    if (isRefusal(right)) return right
    return (
      this.#comparing(name)?.tracked(left, right, {
        ids: { next: () => freshId('x').slice(2) },
        author: from.author.id,
        authorName: from.author.name,
        now,
      }) ?? notComparable()
    )
  }
  #read(
    type: string,
    { bytes, name, delimited }: Extract<Beginning, { readonly kind: 'office' }>,
  ): { readonly snapshot: Uint8Array; readonly notes: readonly string[] } | Refusal {
    return passwordNeeded(bytes) ?? this.#readable(() => this.#type(type).readOffice(bytes, name, delimited))
  }
  #readable<T>(read: () => T): T | Refusal {
    try {
      return read()
    } catch (error) {
      const report = this.#report
      report(error)
      return refuse(
        'invalid',
        'We could not read this file. It may be damaged. Open it in the program that made it, save it again, and send that',
      )
    }
  }
}
export const onTheSpot = (bench: Workbench): Workshop => ({
  run: (name, takes) => bench.carryOut({ name, takes }),
  close: () => Effect.void,
})
