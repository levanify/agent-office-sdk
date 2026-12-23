import { deflateSync } from 'node:zlib'
import { flatCompound } from '../engines/compound-bytes.ts'
import {
  documentOf,
  drawing,
  holding,
  listed,
  long,
  oldFile,
  packed,
  record,
  short,
  slideSettings,
  streamsOf,
  type OldBox,
  type Piece,
} from './ppt-file.ts'

const top = 0x80000001,
  nothing = 0xffffffff,
  megabyte = 1024 * 1024
const times = <T>(count: number, make: (i: number) => T): readonly T[] =>
  Array.from({ length: count }, (_, i) => make(i))
const slide = (...inside: readonly Piece[]): Piece => holding(1_006, [slideSettings(top, 0), ...inside]),
  master = holding(1_016, [slideSettings(0, 0), drawing([], 1_024)])
const inPlace = (inside: readonly Piece[], kind = 202): Piece =>
  holding(0xf004, [record(0xf00a, [long(9, 0xa00)], kind, 2), record(0xf010, [short(1, 1, 99, 99)]), ...inside])
const words = (text: Uint8Array, more: readonly Piece[] = []): Piece =>
  inPlace([holding(0xf00d, [record(3_999, [long(4)]), record(4_008, [text]), ...more])])
const plain: Readonly<OldBox> = { kind: 1, place: [0, 0, 9, 9] }
const slides = (count: number, partOf: (i: number) => number): Piece =>
  listed(
    0,
    times(count, (i) => [partOf(i), 256 + i]),
  )
const one = (body: Piece, more: readonly Piece[] = [], pictures: Piece = new Uint8Array()): Uint8Array =>
  packed([documentOf([listed(1, [[2, top]]), slides(1, () => 3), ...more]), master, body], { pictures })

const picture = (index: number): Piece => inPlace([record(0xf00b, [short(0x4104), long(index)], 1, 3)], 75)
const shown = (places: readonly number[], pictures: Piece): Uint8Array =>
  one(
    slide(
      drawing(
        [],
        2_048,
        times(places.length, (i) => picture(i + 1)),
      ),
    ),
    [
      holding(1_035, [
        holding(0xf000, [
          holding(
            0xf001,
            places.map((at) => record(0xf007, [Buffer.alloc(20), long(0, 1, at, 0)])),
          ),
        ]),
      ]),
    ],
    pictures,
  )
function metafile(claimed: number, really: number): Piece {
  const small = deflateSync(Buffer.alloc(really))
  return record(
    0xf01a,
    [Buffer.alloc(16), long(claimed, 0, 0, 100, 100, 1_000, 1_000, small.length), Buffer.from([0, 0xfe]), small],
    0x3d4,
  )
}

export const nestedGroups = (depth: number): Uint8Array => {
  let group = inPlace([])
  for (let i = 0; i < depth; i++) group = holding(0xf003, [inPlace([]), group])
  return one(slide(drawing([], 2_048, [group])))
}
export const recordPastParent = (): Uint8Array =>
  one(slide(Buffer.concat([short(0xf, 1_036), long(64)]), holding(1_035, [])))
export const historyInCircle = (): Uint8Array => packed([documentOf([])], { before: (at) => at })
export function repeatedHistory(): Uint8Array {
  const document = documentOf([]),
    list = record(
      6_002,
      times(200, () => long((4_000 << 20) | 1, ...times(4_000, () => 0))),
    ),
    start = document.length + list.length,
    edits = times(9_000, (i) => {
      const before = i === 8_999 ? 0 : start + (i + 1) * 36
      return record(4_085, [long(0, 0, before, document.length, 1, 1, 1)])
    })
  return flatCompound(
    new Map([
      ['Current User', record(4_086, [long(0x14, 0xe391c05f, start), short(0, 0x3f4, 0x103)])],
      ['PowerPoint Document', Buffer.concat([document, list, ...edits])],
    ]),
  )
}
export const manySlides = (count: number): Uint8Array =>
  oldFile({ slides: times(count, () => ({ boxes: [plain], notes: 'Said' })) })
export const sameSlideOften = (count: number): Uint8Array =>
  packed([
    documentOf([listed(1, [[2, top]]), slides(count, () => 3)]),
    master,
    slide(
      drawing(
        times(1_500, () => plain),
        2_048,
      ),
    ),
  ])
export const samePlaceOften = (count: number): Uint8Array =>
  packed(
    [
      documentOf([listed(1, [[2, top]]), slides(count, (i) => 3 + i)]),
      master,
      slide(
        drawing(
          times(1_500, () => plain),
          2_048,
        ),
      ),
      ...times(count - 1, () => new Uint8Array()),
    ],
    { places: (all) => all.map((at, i) => (i < 2 ? at : (all[2] ?? 0))) },
  )
export function mastersInCircle(): Uint8Array {
  const follows = (above: number): Piece => holding(1_006, [slideSettings(above, 0), drawing([], 1_024)])
  return packed([
    documentOf([
      listed(1, [
        [2, top],
        [3, top + 1],
      ]),
      slides(1, () => 4),
    ]),
    follows(top + 1),
    follows(top),
    slide(drawing([{ ...plain, kind: 202, text: { type: 0, words: 'Round' } }], 2_048)),
  ])
}
export function sameWordsOften(shapes: number): Uint8Array {
  const text = Buffer.from(times(200_000, (i) => (i % 2 === 0 ? 97 : 13)))
  return packed([
    documentOf([
      listed(1, [[2, top]]),
      holding(4_080, [record(1_011, [long(3, 0, 0, 256, 0)]), record(3_999, [long(1)]), record(4_008, [text])]),
    ]),
    master,
    slide(
      drawing(
        [],
        2_048,
        times(shapes, () => inPlace([holding(0xf00d, [record(3_998, [long(0)])])])),
      ),
    ),
  ])
}
export const onlyReturns = (count: number): Uint8Array =>
  one(slide(drawing([], 2_048, [words(Buffer.alloc(count, 13))])))
export function manyLinks(count: number): Uint8Array {
  const action = holding(4_082, [record(4_083, [long(0, 1), Buffer.from([4, 0, 0, 0, 8, 0, 0, 0])])])
  const links = times(count, (i) => [action, record(4_063, [long(i * 2, i * 2 + 1)])]).flat()
  return one(slide(drawing([], 2_048, [words(Buffer.alloc(count * 2, 97), links)])))
}
export const longFooters = (count: number): Uint8Array =>
  packed([
    documentOf([
      listed(1, [[2, top]]),
      slides(count, (i) => 3 + i),
      holding(4_057, [record(4_058, [short(0, 0x20)]), record(4_026, [Buffer.alloc(2_000_000, 'a')], 2)], 3),
    ]),
    holding(1_016, [
      slideSettings(0, 0),
      drawing(
        times(200, () => ({ ...plain, placeholder: 9, text: { type: 4, words: 'Foot' } })),
        1_024,
      ),
    ]),
    ...times(count, () => slide(drawing([], 2_048))),
  ])
export const claimedPicture = (claimed: number): Uint8Array => shown([0], metafile(claimed, 100))
export const samePictureOften = (count: number): Uint8Array =>
  shown(
    times(count, () => 0),
    record(0xf01e, [Buffer.alloc(2_000_000, 7)], 0x6e0),
  )
export function swellingPictures(count: number): Uint8Array {
  const each = metafile(60 * megabyte, 60 * megabyte)
  return shown(
    times(count, (i) => i * each.length),
    Buffer.concat(times(count, () => each)),
  )
}

function patched(parts: ReadonlyMap<string, Uint8Array>, change: (file: Buffer, row: number, name: string) => void) {
  const file = Buffer.from(flatCompound(parts)),
    from = (file.readUInt32LE(48) + 1) * 512
  for (let row = from + 128; row <= from + parts.size * 128; row += 128)
    change(file, row, file.toString('utf16le', row, row + file.readUInt16LE(row + 64) - 2))
  return new Uint8Array(file)
}
export function sharedStreams(count: number): Uint8Array {
  const size = 4_000_000,
    parts = new Map([...streamsOf([documentOf([])]), ['Big', Buffer.alloc(size)]])
  for (let i = 0; i < count; i++) parts.set('Same ' + i, new Uint8Array())
  let start = 0
  patched(parts, (file, row, name) => {
    if (name === 'Big') start = file.readUInt32LE(row + 116)
  })
  return patched(parts, (file, row, name) => {
    if (!name.startsWith('Same')) return
    file.writeUInt32LE(start, row + 116)
    file.writeUInt32LE(size, row + 120)
  })
}
export function nestedFolders(depth: number): Uint8Array {
  let next = 1
  return patched(new Map(times(depth, (i) => [String(i).padStart(31, 'x'), new Uint8Array()])), (file, row) => {
    file[row + 66] = 1
    file.writeUInt32LE(nothing, row + 72)
    file.writeUInt32LE(next === depth ? nothing : ++next, row + 76)
  })
}
