import { Buffer } from 'node:buffer'
import { deflateSync } from 'node:zlib'
import {
  long,
  oldPlex,
  oldWordFile,
  short,
  type OldParagraph,
  type OldStory,
  type OldWord,
  type Property,
} from './old-word-file.ts'

const special: Property = [0x0855, 1],
  bytes = (values: readonly number[]): Buffer => Buffer.from(values.map((v) => v & 255)),
  times = <T>(count: number, make: (index: number) => T): readonly T[] =>
    Array.from({ length: count }, (_, i) => make(i)),
  record = (kind: number, extra: number, body: Buffer, version = 0): Buffer =>
    Buffer.concat([bytes([...short((extra << 4) | version), ...short(kind), ...long(body.length)]), body]),
  folder = (kind: number, inside: readonly Buffer[]): Buffer => record(kind, 0, Buffer.concat(inside), 15),
  manySettings = (length: number): Buffer => Buffer.concat(times(Math.floor(length / 3), () => bytes([0x35, 0x08, 1]))),
  marked = (letter: string, look: readonly Property[] = []): OldParagraph['runs'][number] => ({
    text: letter,
    look: [special, ...look],
  })
const file = (stories: OldWord['stories'], more: Partial<OldWord> = {}): Uint8Array =>
  oldWordFile({
    stories,
    styles: [{ name: 'Normal', kind: 1 }],
    fonts: ['Arial'],
    sections: [{ to: 1, look: [] }],
    tables: new Map(),
    ...more,
  })
const words = (count: number, text = 'ab '): OldStory => times(count, () => ({ runs: [text] })),
  textBox = (number: number, box: number): Buffer =>
    folder(0xf004, [
      record(0xf00a, 202, bytes([...long(number), ...long(0xa00)]), 2),
      record(0xf00b, 1, bytes([...short(0x80), ...long(box << 16)]), 3),
    ]),
  drawings = (shapes: readonly Buffer[]): Buffer =>
    Buffer.concat([
      folder(0xf000, []),
      bytes([0]),
      folder(0xf002, [
        folder(0xf003, [folder(0xf004, [record(0xf00a, 0, bytes([...long(1), ...long(0)]), 2)]), ...shapes]),
      ]),
    ]),
  floats = (at: readonly number[], numbers: readonly number[], end: number): Buffer =>
    oldPlex(
      [...at, end],
      numbers.map((n) =>
        bytes([...long(n), ...long(0), ...long(0), ...long(1440), ...long(720), ...short(0x74), ...long(0)]),
      ),
    )

export const pieceSettingsForEveryRun = (runs: number): Uint8Array => {
  const more = manySettings(64_000),
    plex = oldPlex([0, 4 * runs + 2], [bytes([0, 0, ...long((2048 * 2) | 0x40000000), 1, 0])])
  return file(
    { text: times(runs, () => ({ runs: ['abc'], look: [] })) },
    {
      tables: new Map([
        [33, Buffer.concat([bytes([1, ...short(more.length)]), more, bytes([2, ...long(plex.length)]), plex])],
      ]),
    },
  )
}
export const farSettingsForEveryParagraph = (paragraphs: number): Uint8Array => {
  const more = manySettings(64_000)
  return file(
    { text: times(paragraphs, () => ({ runs: ['ab '], look: times(20, () => [0x6646, ...long(0)] as const) })) },
    { data: Buffer.concat([bytes(short(more.length)), more]) },
  )
}
export const sectionsThatShareSettings = (sections: number): Uint8Array =>
  file(
    { text: [{ runs: ['\u007F\u007F' + ' '.repeat(32_639)] }] },
    {
      tables: new Map([
        [
          6,
          oldPlex(
            times(sections + 1, (i) => i),
            times(sections, () => bytes([0, 0, ...long(2048), 0, 0, 255, 255, 255, 255])),
          ),
        ],
      ]),
    },
  )
export const boxesInsideThemselves = (anchors: number): Uint8Array =>
  file(
    {
      text: [{ runs: [marked('\u0008')] }],
      textBoxes: [{ runs: [marked('\u0008'.repeat(anchors))] }, { runs: [] }],
    },
    {
      tables: new Map([
        [
          40,
          floats(
            [0, ...times(anchors, (i) => 2 + i)],
            times(anchors + 1, () => 1025),
            anchors + 4,
          ),
        ],
        [50, drawings([textBox(1025, 1)])],
        [56, oldPlex([0, anchors + 1, anchors + 2], [Buffer.alloc(22), Buffer.alloc(22)])],
      ]),
    },
  )
export const manyBoxes = (boxes: number): Uint8Array =>
  file(
    {
      text: times(boxes, () => ({ runs: [marked('\u0008')] })),
      textBoxes: times(boxes + 1, () => ({ runs: ['abc'] })),
    },
    {
      tables: new Map([
        [
          40,
          floats(
            times(boxes, (i) => 2 * i),
            times(boxes, (i) => 1025 + i),
            2 * boxes + 1,
          ),
        ],
        [50, drawings(times(boxes, (i) => textBox(1025 + i, i + 1)))],
        [
          56,
          oldPlex(
            times(boxes + 2, (i) => 4 * i),
            times(boxes + 1, () => Buffer.alloc(22)),
          ),
        ],
      ]),
    },
  )
function swelling(megabytes: number): Buffer {
  const plain = megabytes * 1024 * 1024,
    packed = deflateSync(Buffer.alloc(plain)),
    picture = record(
      0xf01a,
      0x3d4,
      Buffer.concat([
        Buffer.alloc(16),
        bytes([...long(plain), ...times(24, () => 0), ...long(packed.length), 0, 0xfe]),
        packed,
      ]),
    ),
    head = Buffer.alloc(68),
    body = Buffer.concat([folder(0xf004, [record(0xf00a, 75, bytes([...long(1), ...long(0xa00)]), 2)]), picture])
  head.writeUInt32LE(68 + body.length, 0)
  for (const [at, value] of [
    [4, 68],
    [6, 0x64],
    [28, 1440],
    [30, 720],
    [32, 1000],
    [34, 1000],
  ] as const)
    head.writeUInt16LE(value, at)
  return Buffer.concat([head, body])
}
const pictureAt = (at: number, places = 1): OldParagraph['runs'][number] =>
  marked('\u0001'.repeat(places), [[0x6a03, ...long(at)]])
export const onePictureManyTimes = (places: number, megabytes: number): Uint8Array =>
  file({ text: [{ runs: [pictureAt(0, places)] }] }, { data: swelling(megabytes) })
export const swellingPictures = (pictures: number, megabytes: number): Uint8Array => {
  const one = swelling(megabytes)
  return file(
    { text: [{ runs: times(pictures, (i) => pictureAt(i * one.length)) }] },
    { data: Buffer.concat(times(pictures, () => one)) },
  )
}
export const nestedFields = (deep: number): Uint8Array =>
  file({ text: [{ runs: [marked('\u0013'.repeat(deep) + '\u0015'.repeat(deep))] }] })
export const commentsThatShareWords = (comments: number, letters: number): Uint8Array =>
  file(
    { text: [{ runs: [marked('\u0005'.repeat(comments))] }], comments: words(letters / 4) },
    {
      tables: new Map([
        [
          4,
          oldPlex(
            times(comments + 1, (i) => i),
            times(comments, () => Buffer.alloc(30)),
          ),
        ],
        [5, oldPlex(times(comments + 2, (i) => (i % 2 === 0 ? 0 : letters)))],
      ]),
    },
  )
export const headersThatShareWords = (sections: number, letters: number): Uint8Array =>
  file(
    { text: words(sections, 'a'), headers: words(letters / 4) },
    {
      sections: times(sections, (i) => ({ to: 2 * i + 2, look: [] })),
      tables: new Map([[11, oldPlex(times(6 * sections + 8, (i) => (i % 2 === 0 ? 0 : letters)))]]),
    },
  )
