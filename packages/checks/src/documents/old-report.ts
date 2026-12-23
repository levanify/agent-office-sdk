import { Buffer } from 'node:buffer'
import type { StoredPart } from './old-storage.ts'
import {
  lengthOf,
  long,
  oldPlex,
  oldWordFile,
  oldWords,
  short,
  type OldParagraph,
  type OldStory,
  type OldWord,
  type Property,
} from './old-word-file.ts'

const special: Property = [0x0855, 1],
  bold: Property = [0x0835, 1],
  inTable: Property = [0x2416, 1],
  bytes = (...values: readonly number[]): Buffer => Buffer.from(values.map((v) => v & 255)),
  dated = (minute: number, hour: number, day: number, month: number, year: number): readonly number[] =>
    long(minute | (hour << 6) | (day << 11) | (month << 16) | ((year - 1900) << 20)),
  when = dated(30, 9, 5, 11, 2026)
export const dot = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  'base64',
)
const record = (kind: number, extra: number, body: Buffer, version = 0): Buffer =>
    Buffer.concat([bytes(...short((extra << 4) | version), ...short(kind), ...long(body.length)), body]),
  folder = (kind: number, ...inside: readonly Buffer[]): Buffer => record(kind, 0, Buffer.concat(inside), 15),
  settings = (all: readonly (readonly [number, number | string])[]): Buffer =>
    record(
      0xf00b,
      all.length,
      Buffer.concat([
        ...all.map(([code, value]) =>
          typeof value === 'string'
            ? bytes(...short(code | 0x8000), ...long(2 * value.length + 2))
            : bytes(...short(code), ...long(value)),
        ),
        ...all.flatMap(([, value]) => (typeof value === 'string' ? [Buffer.from(`${value}\0`, 'utf16le')] : [])),
      ]),
      3,
    ),
  shape = (kind: number, number: number, ...inside: readonly Buffer[]): Buffer =>
    folder(0xf004, record(0xf00a, kind, bytes(...long(number), ...long(0xa00)), 2), ...inside)
function pictureData(): Buffer {
  const head = Buffer.alloc(68),
    body = Buffer.concat([
      shape(
        75,
        1,
        settings([
          [0x104, 1],
          [0x381, 'A red dot'],
        ]),
      ),
      record(0xf01e, 0x6e0, Buffer.concat([Buffer.alloc(17), dot])),
    ])
  head.writeUInt32LE(68 + body.length, 0)
  for (const [at, value] of [
    [4, 68],
    [6, 0x64],
    [28, 1440],
    [30, 720],
    [32, 1000],
    [34, 500],
  ] as const)
    head.writeUInt16LE(value, at)
  return Buffer.concat([head, body])
}
const row = (cells: readonly (readonly [number, number])[], edges: readonly number[]): Property => {
  const told = [
    cells.length,
    ...edges.flatMap(short),
    ...cells.flatMap(([flags]) => [...short(flags), ...Array.from({ length: 18 }, () => 0)]),
  ]
  return [0xd608, ...short(told.length + 1), ...told]
}
const cell = (text: string): OldParagraph => ({ runs: [text], look: [inTable], ends: '\u0007' }),
  rowEnd = (
    cells: readonly (readonly [number, number])[],
    edges: readonly number[],
    ...more: readonly Property[]
  ): OldParagraph => ({
    runs: [''],
    look: [inTable, [0x2417, 1], row(cells, edges), ...more],
    ends: '\u0007',
  })
const numbered: readonly Property[] = [
  [0x260a, 0],
  [0x460b, ...short(1)],
]
const body = (): OldStory => [
  { runs: ['Results'], style: 1 },
  {
    runs: [
      'Revenue grew ',
      { text: '12%', look: [bold, [0x4a43, ...short(28)], [0x6870, 0xc0, 0x10, 0x20, 0]] },
      { text: '\u0002', look: [special, [0x2a48, 1]] },
      ' in 東京',
      { text: '\u0005', look: [special] },
    ],
    look: [
      [0x2461, 1],
      [0xa414, ...short(240)],
    ],
  },
  { runs: ['Open the books'], look: numbered },
  { runs: ['Close the books'], look: numbered },
  cell('Region'),
  cell('Revenue'),
  cell(''),
  rowEnd(
    [
      [0x20 | 0x40, 0],
      [1, 0],
      [2, 0],
    ],
    [-108, 2892, 5892, 8892],
    [0x3404, 1],
  ),
  cell(''),
  cell('2025'),
  cell('2026'),
  rowEnd(
    [
      [0x20, 0],
      [0, 0],
      [0, 0],
    ],
    [-108, 2892, 5892, 8892],
  ),
  {
    runs: [
      'See ',
      { text: '\u0013', look: [special] },
      ' REF Results \\h ',
      { text: '\u0014', look: [special] },
      'Results',
      { text: '\u0015', look: [special] },
    ],
  },
  {
    runs: [
      'Growth was ',
      {
        text: '10%',
        look: [
          [0x0800, 1],
          [0x4863, ...short(1)],
          [0x6864, ...when],
        ],
      },
      {
        text: '12%',
        look: [
          [0x0801, 1],
          [0x4804, ...short(1)],
          [0x6805, ...when],
        ],
      },
    ],
  },
  {
    runs: [
      { text: '\u0001', look: [special, [0x6a03, ...long(0)]] },
      { text: '\u0008', look: [special] },
    ],
  },
  { runs: ['Last of the first section'], look: [[0x460b, ...short(9)]], ends: '\f' },
  {
    runs: [
      {
        text: 'Closing words',
        look: [
          [0x4a30, ...short(2)],
          [0x0836, 0x81],
        ],
      },
    ],
  },
]
const landscape: readonly Property[] = [
  [0xb01f, ...short(16838)],
  [0xb020, ...short(11906)],
  [0x301d, 2],
  [0x500b, ...short(1)],
  [0x900c, ...short(720)],
]
const find = (story: OldStory, words: string): number =>
  story
    .map(({ runs, ends = '\r' }) => runs.map((r) => (typeof r === 'string' ? r : r.text)).join('') + ends)
    .join('')
    .indexOf(words)
function lists(): { readonly head: Buffer; readonly levels: Buffer; readonly used: Buffer } {
  const text = Buffer.from('Step \0:', 'utf16le'),
    level = Buffer.concat([
      bytes(...long(4), 1, 0, 6, 0, 0, 0, 0, 0, 0, 0, 0, 0, ...long(0), ...long(0), 0, 0, 0, 0),
      bytes(...short(text.length / 2)),
      text,
    ])
  return {
    head: bytes(...short(1), ...long(77), ...long(0), ...Array.from({ length: 18 }, () => 255), 1, 0),
    levels: level,
    used: Buffer.concat([
      bytes(...long(1), ...long(77), ...Array.from({ length: 12 }, () => 0)),
      bytes(255, 255, 255, 255),
    ]),
  }
}
const floats = (at: number, end: number, number: number): Buffer =>
  oldPlex(
    [at, end],
    [bytes(...long(number), ...long(1440), ...long(200), ...long(4320), ...long(1640), ...short(0x74), 0, 0, 0, 0)],
  )
export function oldReport(change: Partial<OldWord> = {}, more: readonly StoredPart[] = []): Buffer {
  const text = body(),
    footnotes: OldStory = [{ runs: [{ text: '\u0002', look: [special] }, ' Before tax'] }],
    comments: OldStory = [{ runs: [{ text: '\u0005', look: [special] }, 'Check this number'] }],
    header: OldStory = [{ runs: ['Group report', { text: '\u0008', look: [special] }] }, { runs: [] }],
    boxes: OldStory = [{ runs: ['Words in a box'] }, { runs: [] }],
    headerBoxes: OldStory = [{ runs: ['Words above the page'] }, { runs: [] }],
    end = lengthOf(text),
    firstSection = find(text, 'Closing words'),
    list = lists(),
    [noteAt, commentAt, from, boxAt, headingEnd] = [
      find(text, '\u0002'),
      find(text, '\u0005'),
      find(text, '12%'),
      find(text, '\u0008'),
      find(text, '\r'),
    ],
    headerLength = lengthOf(header)
  const box = (where: number, number: number, name: string): Buffer =>
    Buffer.concat([
      bytes(where),
      folder(
        0xf002,
        folder(
          0xf003,
          shape(0, number - 1),
          shape(
            202,
            number,
            settings([
              [0x80, 0x10000],
              [0x181, 0x00ccffff],
              [0x381, name],
            ]),
          ),
        ),
      ),
    ])
  const drawing = Buffer.concat([folder(0xf000), box(0, 1025, 'A note'), box(1, 2049, 'A header note')])
  return oldWordFile({
    stories: { text, footnotes, headers: header, comments, textBoxes: boxes, headerTextBoxes: headerBoxes },
    styles: [
      { name: 'Normal', kind: 1, run: [[0x4a43, ...short(22)]] },
      {
        name: 'heading 1',
        kind: 1,
        paragraph: [
          [0x2406, 1],
          [0x2640, 0],
        ],
        run: [bold, [0x4a43, ...short(32)]],
      },
      { name: 'Quiet', kind: 2, run: [[0x0836, 1]] },
    ],
    fonts: ['Times New Roman', 'Arial'],
    sections: [
      {
        to: firstSection,
        look: [
          [0xb01f, ...short(11906)],
          [0xb020, ...short(16838)],
        ],
      },
      { to: end, look: landscape },
    ],
    tables: new Map([
      [2, oldPlex([noteAt, end + 1], [bytes(1, 0)])],
      [3, oldPlex([0, lengthOf(footnotes), lengthOf(footnotes) + 1])],
      [
        4,
        oldPlex(
          [commentAt, end + 1],
          [
            Buffer.concat([
              bytes(2, 0),
              Buffer.from('AB\0\0\0\0\0\0\0', 'utf16le'),
              bytes(0, 0, 0, 0, 0, 0, 9, 0, 0, 0),
            ]),
          ],
        ),
      ],
      [5, oldPlex([0, lengthOf(comments), lengthOf(comments) + 1])],
      [
        11,
        oldPlex([
          0,
          0,
          0,
          0,
          0,
          0,
          0,
          0,
          headerLength,
          headerLength,
          headerLength,
          ...Array.from({ length: 10 }, () => headerLength),
        ]),
      ],
      [21, oldWords(['Results'])],
      [22, oldPlex([0, end + 1], [bytes(0, 0, 0, 0)])],
      [23, oldPlex([headingEnd, end + 1])],
      [31, Buffer.from([0, 0, 0, 0, 0, 0x80, 0, 0, 0, 0, 0xd0, 0x02, ...Array.from({ length: 72 }, () => 0)])],
      [36, Buffer.concat([bytes(3, 0), Buffer.from('Ana', 'utf16le')])],
      [37, oldWords([''], [bytes(0, 0, 9, 0, 0, 0, 255, 255, 255, 255)])],
      [40, floats(boxAt, end + 1, 1025)],
      [41, floats(find(header, '\u0008'), headerLength + 1, 2049)],
      [42, oldPlex([from, end + 1], [bytes(0, 0, 0, 0)])],
      [43, oldPlex([commentAt, end + 1])],
      [50, drawing],
      [51, oldWords(['Unknown', 'Reviewer One'])],
      [56, oldPlex([0, lengthOf(boxes), lengthOf(boxes) + 1], [Buffer.alloc(22), Buffer.alloc(22)])],
      [58, oldPlex([0, lengthOf(headerBoxes), lengthOf(headerBoxes) + 1], [Buffer.alloc(22), Buffer.alloc(22)])],
      [73, list.head],
      [74, list.used],
    ]),
    afterTables: new Map([[73, list.levels]]),
    data: pictureData(),
    more: [...more],
    ...change,
  })
}
