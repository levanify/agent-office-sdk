import { NotAnOfficeFile } from '@office/ooxml'
import { OldPictures } from './ppt-pictures.ts'
import { drawingOf, type OldDrawing, type OldShape } from './ppt-shapes.ts'
import { hexOf, masterLevels, type OldLevel } from './ppt-styles.ts'
import { textBlocks, textOf, type OldText } from './ppt-text.ts'
import { Cursor, kinds, ofKind, recordAt, recordsIn, Room, wideText, type OldRecord, damaged } from './ppt-records.ts'

export interface OldSheet {
  readonly number: number
  readonly drawing: OldDrawing
  readonly colours: readonly string[] | undefined
}
export interface OldMaster extends OldSheet {
  readonly above: number
  readonly styles: ReadonlyMap<number, readonly OldLevel[]>
}
export interface OldFoot {
  readonly date: boolean
  readonly number: boolean
  readonly footer: boolean
  readonly dateText: string | undefined
  readonly footerText: string
}
export interface OldSlide extends OldSheet {
  readonly foot: OldFoot | undefined
  readonly master: number
  readonly notes: string
  readonly hidden: boolean
  readonly advanceMs: number | undefined
  readonly follows: { readonly shapes: boolean; readonly colours: boolean; readonly background: boolean }
}
export interface OldPresentation {
  readonly width: number
  readonly height: number
  readonly firstNumber: number
  readonly fonts: readonly string[]
  readonly links: ReadonlyMap<number, string>
  readonly pictures: OldPictures
  readonly otherText: readonly OldLevel[]
  readonly masters: ReadonlyMap<number, OldMaster>
  readonly slides: readonly OldSlide[]
  readonly has: {
    readonly macros: boolean
    readonly comments: boolean
    readonly motion: boolean
    readonly media: boolean
  }
}
const encrypted = 0xf3d1c4df,
  mostSlides = 10_000,
  mostEdits = 10_000,
  mostPlaces = 1_048_576,
  mostFootLetters = 255
const other = 4
const locked = (): NotAnOfficeFile =>
  new NotAnOfficeFile('This PowerPoint file has a password. Save a copy without one and open that')

function persisted(
  data: DataView,
  start: number,
): { readonly places: ReadonlyMap<number, number>; readonly document: number } {
  const places = new Map<number, number>(),
    seen = new Set<number>()
  let read = 0,
    document: number | undefined
  for (let at = start; at !== 0 || seen.size === 0;) {
    if (seen.has(at) || seen.size > mostEdits) throw damaged('Its history runs in a circle')
    seen.add(at)
    const edit = recordAt(data, at)
    if (edit.type !== kinds.userEdit) throw damaged('Its history is missing')
    const cursor = new Cursor(edit.data)
    cursor.skip(8)
    const [before, directory, main] = [cursor.long(), cursor.long(), cursor.long()]
    if (edit.data.byteLength >= 32) throw locked()
    document ??= main
    const list = recordAt(data, directory)
    if (list.type !== kinds.persistDirectory) throw damaged('Its list of parts is missing')
    const entries = new Cursor(list.data)
    while (entries.left >= 4) {
      const head = entries.long()
      read += head >>> 20
      if (read > mostPlaces) throw damaged('Its history is too long')
      for (let i = 0; i < head >>> 20; i++) {
        const place = entries.long(),
          number = (head & 0xfffff) + i
        if (!places.has(number)) places.set(number, place)
      }
    }
    at = before
  }
  if (document === undefined) throw damaged('Its document is missing')
  return { places, document }
}
interface Listed {
  readonly part: number
  readonly number: number
  readonly outline: readonly OldText[]
}
function listed(document: readonly OldRecord[], instance: number, room: Room): readonly Listed[] {
  const list = ofKind(document, kinds.slideList, instance),
    all: { readonly part: number; readonly number: number; readonly from: number }[] = [],
    inside = list === undefined ? [] : recordsIn(list)
  for (const [i, record] of inside.entries()) {
    if (record.type !== kinds.slidePersist) continue
    const cursor = new Cursor(record.data),
      part = cursor.long()
    cursor.skip(8)
    all.push({ part, number: cursor.long(), from: i + 1 })
  }
  if (all.length > mostSlides) throw damaged('It has too many slides')
  return all.map(({ part, number, from }, i) => ({
    part,
    number,
    outline: textBlocks(inside.slice(from, (all[i + 1]?.from ?? inside.length + 1) - 1)).flatMap(
      (block) => textOf(block, room) ?? [],
    ),
  }))
}
function coloursOf(records: readonly OldRecord[]): readonly string[] | undefined {
  const atom = ofKind(records, kinds.colours, 1)
  if (atom === undefined || atom.data.byteLength < 32) return undefined
  return Array.from({ length: 8 }, (_, i) =>
    hexOf(atom.data.getUint8(i * 4), atom.data.getUint8(i * 4 + 1), atom.data.getUint8(i * 4 + 2)),
  )
}
function footOf(record: OldRecord | undefined): OldFoot | undefined {
  const all = record === undefined ? [] : recordsIn(record),
    atom = ofKind(all, kinds.headersFootersAtom)
  if (atom === undefined || atom.data.byteLength < 4) return undefined
  const shown = atom.data.getUint16(2, true),
    said = (instance: number): string | undefined => {
      const words = ofKind(all, kinds.words, instance)
      return words === undefined
        ? undefined
        : wideText(words.data, 0, Math.min(words.data.byteLength, mostFootLetters * 2))
    }
  return {
    date: (shown & 1) !== 0,
    number: (shown & 8) !== 0,
    footer: (shown & 0x20) !== 0,
    dateText: (shown & 4) === 0 ? undefined : said(0),
    footerText: said(2) ?? '',
  }
}
const stylesIn = (records: readonly OldRecord[]): ReadonlyMap<number, readonly OldLevel[]> =>
  new Map(records.filter((r) => r.type === kinds.masterStyle).map((r) => [r.instance, masterLevels(r)]))
const notesText = (records: readonly OldRecord[], room: Room): string =>
  drawingOf(records, { outline: [], room })
    .shapes.filter((s) => s.placeholder === 0x0c || s.placeholder === 0x06)
    .flatMap((s) => s.text?.paragraphs.map((p) => p.runs.map((r) => r.text).join('')) ?? [])
    .join('\n')
function linksIn(document: readonly OldRecord[]): ReadonlyMap<number, string> {
  const list = ofKind(document, kinds.links)
  return new Map(
    (list === undefined ? [] : recordsIn(list)).flatMap((record) => {
      if (record.type !== kinds.link) return []
      const all = recordsIn(record),
        number = ofKind(all, kinds.linkNumber),
        target = ofKind(all, kinds.words, 1)
      return number === undefined || number.data.byteLength < 4 || target === undefined
        ? []
        : [[number.data.getUint32(0, true), wideText(target.data)] as const]
    }),
  )
}
function hasMotion(records: readonly OldRecord[], drawing: OldDrawing): boolean {
  if (drawing.shapes.some(moves)) return true
  const tags = ofKind(records, kinds.tags)
  return (tags === undefined ? [] : recordsIn(tags)).some((tag) => {
    const all = tag.type === kinds.tag ? recordsIn(tag) : [],
      name = ofKind(all, kinds.words),
      data = ofKind(all, kinds.tagData)
    return (
      name !== undefined &&
      data !== undefined &&
      wideText(name.data) === '___PPT10' &&
      recordsIn(data).some((r) => r.type === kinds.timeline)
    )
  })
}
const mediaKinds: readonly number[] = [4_102, 4_103, 4_109, 4_110, 4_111, 4_112]
function hasMedia(document: readonly OldRecord[]): boolean {
  const list = ofKind(document, kinds.links)
  return list !== undefined && recordsIn(list).some((record) => mediaKinds.includes(record.type))
}
const moves = (shape: OldShape): boolean => shape.moves || shape.members.some(moves)

function hasMacros(document: readonly OldRecord[]): boolean {
  const list = ofKind(document, kinds.documentInfo),
    around = list === undefined ? undefined : ofKind(recordsIn(list), kinds.macros),
    atom = around === undefined ? undefined : ofKind(recordsIn(around), kinds.macrosAtom)
  return atom !== undefined && atom.data.byteLength >= 8 && atom.data.getUint32(4, true) !== 0
}
const olderStreams: readonly string[] = ['PP40', 'PowerPoint 4.0'],
  newerHalf = 'PP97_DUALSTORAGE/'
function newestOf(all: ReadonlyMap<string, Uint8Array>): ReadonlyMap<string, Uint8Array> {
  return all.has(newerHalf + 'PowerPoint Document')
    ? new Map(
        [...all].flatMap(([name, bytes]) =>
          name.startsWith(newerHalf) ? [[name.slice(newerHalf.length), bytes]] : [],
        ),
      )
    : all
}
export function oldPresentation(all: ReadonlyMap<string, Uint8Array>): OldPresentation {
  const streams = newestOf(all)
  if (streams.has('EncryptedSummary')) throw locked()
  const file = streams.get('PowerPoint Document'),
    user = streams.get('Current User')
  if (file === undefined || user === undefined || streams.has('PersistentStorage Directory'))
    throw new NotAnOfficeFile(
      file !== undefined || olderStreams.some((name) => streams.has(name))
        ? 'This is a PowerPoint 95 file, or an older one. Save it as PPTX and open that'
        : 'This is not a PowerPoint file',
    )
  const start = new Cursor(new DataView(user.buffer, user.byteOffset, user.byteLength))
  start.skip(12)
  if (start.long() === encrypted) throw locked()
  const data = new DataView(file.buffer, file.byteOffset, file.byteLength),
    { places, document: main } = persisted(data, start.long())
  const room = new Room()
  let unread = data.byteLength
  const part = (number: number): OldRecord | undefined => {
    const at = places.get(number)
    if (at === undefined) return undefined
    const record = recordAt(data, at)
    unread -= record.data.byteLength
    if (unread < 0) throw damaged('Its parts overlap')
    return record
  }
  const root = part(main)
  if (root?.type !== kinds.document) throw damaged('Its document is missing')
  const document = recordsIn(root),
    atom = ofKind(document, kinds.documentAtom),
    environment = ofKind(document, kinds.environment),
    around = environment === undefined ? [] : recordsIn(environment)
  if (atom === undefined) throw damaged('Its settings are missing')
  const settings = new Cursor(atom.data),
    [width, height] = [settings.whole(), settings.whole()]
  if (width < 576 || height < 576 || width > 32_256 || height > 32_256) throw damaged('Its slides have no usable size')
  settings.skip(24)
  const firstNumber = settings.short(),
    fonts = ofKind(around, kinds.fonts),
    group = ofKind(document, kinds.drawingGroup),
    store = group === undefined ? undefined : ofKind(recordsIn(group), kinds.drawingStore),
    stored = store === undefined ? [] : recordsIn(store),
    pictures = ofKind(stored, kinds.pictureStore)
  const masters = new Map<number, OldMaster>()
  for (const { part: number, number: id } of listed(document, 1, room)) {
    const record = part(number)
    if (record === undefined || (record.type !== kinds.mainMaster && record.type !== kinds.slide)) continue
    const records = recordsIn(record),
      own = ofKind(records, kinds.slideAtom)
    masters.set(id, {
      number: id,
      drawing: drawingOf(records, { outline: [], room }),
      colours: coloursOf(records),
      above: own === undefined || own.data.byteLength < 16 ? 0 : own.data.getUint32(12, true),
      styles: stylesIn(records),
    })
  }
  const notes = new Map(listed(document, 2, room).map((n) => [n.number, n.part]))
  let motion = false,
    comments = false
  const slides = listed(document, 0, room).flatMap(({ part: number, number: id, outline }): readonly OldSlide[] => {
    const record = part(number)
    if (record?.type !== kinds.slide) return []
    const records = recordsIn(record),
      own = ofKind(records, kinds.slideAtom)
    if (own === undefined || own.data.byteLength < 22) throw damaged('A slide has no settings')
    const show = ofKind(records, kinds.slideShow),
      said = notes.get(own.data.getUint32(16, true)),
      page = said === undefined ? undefined : part(said),
      follows = own.data.getUint16(20, true),
      shown = show === undefined || show.data.byteLength < 14 ? undefined : show.data
    const drawing = drawingOf(records, { outline, room })
    comments ||= records.some((r) => r.type === kinds.comment)
    motion ||= hasMotion(records, drawing) || (shown?.getUint8(9) ?? 0) !== 0
    return [
      {
        number: id,
        drawing,
        colours: coloursOf(records),
        master: own.data.getUint32(12, true),
        foot: footOf(ofKind(records, kinds.headersFooters)) ?? footOf(ofKind(document, kinds.headersFooters, 3)),
        notes: page?.type === kinds.notes ? notesText(recordsIn(page), room) : '',
        hidden: ((shown?.getUint16(10, true) ?? 0) & 4) !== 0,
        advanceMs: ((shown?.getUint16(10, true) ?? 0) & 0x400) === 0 ? undefined : shown?.getInt32(0, true),
        follows: { shapes: (follows & 1) !== 0, colours: (follows & 2) !== 0, background: (follows & 4) !== 0 },
      },
    ]
  })
  return {
    width,
    height,
    firstNumber,
    fonts:
      fonts === undefined
        ? []
        : recordsIn(fonts)
            .filter((r) => r.type === kinds.font)
            .map((r) => wideText(r.data, 0, Math.min(64, r.data.byteLength)).replace(/\0[^]*$/, '')),
    links: linksIn(document),
    pictures: new OldPictures(
      pictures === undefined ? [] : recordsIn(pictures).filter((r) => r.type === kinds.pictureEntry),
      streams.get('Pictures') ?? new Uint8Array(),
    ),
    otherText: stylesIn(around).get(other) ?? [],
    masters,
    slides,
    has: {
      macros: hasMacros(document),
      comments,
      motion,
      media: hasMedia(document),
    },
  }
}
