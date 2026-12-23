import { NotAnOfficeFile } from '@office/ooxml'
import { detailsPart } from './file-details.ts'
import { ReadingRoom } from './reading-room.ts'
import { damaged, nothing, Stream } from './stream.ts'

const places = {
  styles: 1,
  footnoteMarks: 2,
  footnotes: 3,
  commentMarks: 4,
  comments: 5,
  sections: 6,
  headers: 11,
  runs: 12,
  paragraphs: 13,
  fonts: 15,
  bookmarkNames: 21,
  bookmarkStarts: 22,
  bookmarkEnds: 23,
  settings: 31,
  pieces: 33,
  commentAuthors: 36,
  commentTags: 37,
  floating: 40,
  floatingInHeaders: 41,
  commentStarts: 42,
  commentEnds: 43,
  endnoteMarks: 46,
  endnotes: 47,
  drawings: 50,
  reviewers: 51,
  textBoxes: 56,
  headerTextBoxes: 58,
  lists: 73,
  listsUsed: 74,
} as const
export type TablePart = keyof typeof places
export const partIndex = (part: TablePart): number => places[part]
export const stories = [
  'text',
  'footnotes',
  'headers',
  'macros',
  'comments',
  'endnotes',
  'textBoxes',
  'headerTextBoxes',
] as const
export type StoryName = (typeof stories)[number]

export interface OldFile {
  readonly room: ReadingRoom
  readonly main: Stream
  readonly data: Stream
  readonly details: Stream
  readonly table: (part: TablePart) => Stream
  readonly tableFrom: (part: TablePart) => Stream
  readonly tableAt: (index: number) => Stream
  readonly lengths: Readonly<Record<StoryName, number>>
  readonly has: (stream: string) => boolean
}
const refused = (reason: string): never => {
  throw new NotAnOfficeFile(reason)
}
export function openHead(streams: ReadonlyMap<string, Uint8Array>): OldFile {
  const byName = new Map([...streams].map(([path, bytes]) => [path.toUpperCase(), new Stream(bytes)])),
    holds = (name: string): boolean =>
      [...byName.keys()].some((path) => path === name.toUpperCase() || path.startsWith(`${name.toUpperCase()}/`))
  const named = (name: string): Stream | undefined => byName.get(name.toUpperCase())
  if (holds('EncryptedPackage')) refused('This file is locked with a password. Save it without one first')
  const main = named('WordDocument')
  if (main === undefined || main.length < 34) return refused('This is not a Word document')
  const kind = main.word(0),
    version = main.word(2),
    flags = main.word(10)
  if (kind !== 0xa5ec || version < 0x00c1 || version === 0x4252)
    refused('This file is from Word 95 or earlier. Open it in Word or LibreOffice and save it as DOCX')
  if ((flags & 0x0100) !== 0) refused('This file is locked with a password. Save it without one first')
  const table = named((flags & 0x0200) === 0 ? '0Table' : '1Table') ?? damaged(),
    longs = 34 + 2 * main.word(32) + 2,
    pairs = longs + 4 * main.word(longs - 2) + 2,
    count = main.word(pairs - 2)
  const range = (index: number): readonly [number, number] =>
    index >= count ? [0, 0] : [main.long(pairs + 8 * index), main.long(pairs + 8 * index + 4)]
  const between = (index: number): Stream => {
    const [at, size] = range(index)
    return size === 0 ? nothing() : table.part(at, size)
  }
  const length = (index: number): number => main.long(longs + 12 + 4 * index)
  return {
    room: new ReadingRoom(),
    main,
    data: named('Data') ?? nothing(),
    details: named(detailsPart) ?? nothing(),
    table: (part) => between(partIndex(part)),
    tableAt: between,
    tableFrom: (part) => {
      const [at, size] = range(partIndex(part))
      return size === 0 ? nothing() : table.part(at, table.length - at)
    },
    lengths: {
      text: length(0),
      footnotes: length(1),
      headers: length(2),
      macros: length(3),
      comments: length(4),
      endnotes: length(5),
      textBoxes: length(6),
      headerTextBoxes: length(7),
    },
    has: holds,
  }
}
