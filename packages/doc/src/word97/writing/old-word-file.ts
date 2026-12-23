import { writeCompound } from '@office/ooxml'
import { detailsPart } from '../file-details.ts'
import { partIndex, stories, type TablePart } from '../file-head.ts'
import { Bytes, code, four, plex, two, type Codes } from './bytes.ts'
import { pagesOf, paragraphBlob, runBlob, type Blob } from './formatted-pages.ts'
import type { JoinedStories } from './joined-stories.ts'

const textAt = 2048,
  pageBytes = 512,
  pairCount = 0x88,
  pairsAt = 154,
  lengthsAt = 64,
  farParagraph = 0x6646,
  mostInPage = 440
const wordClass = (): Uint8Array => new Uint8Array([6, 9, 2, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46])
export const tableIndexes = {
  oldStyles: 0,
  textFields: 16,
  headerFields: 17,
  footnoteFields: 18,
  commentFields: 19,
  endnoteFields: 48,
  commentDates: 112,
} as const
type TableIndex = keyof typeof tableIndexes

export class OldWordFile {
  readonly #table = new Bytes()
  readonly #places = new Map<number, readonly [number, number]>()
  part(name: TablePart, bytes: Uint8Array, length = bytes.length): void {
    this.#put(partIndex(name), bytes, length)
  }
  own(name: TableIndex, bytes: Uint8Array): void {
    this.#put(tableIndexes[name], bytes, bytes.length)
  }
  #put(number: number, bytes: Uint8Array, length: number): void {
    if (bytes.length === 0) return
    const at = this.#table.toNext(4).length
    this.#table.add(bytes)
    this.#places.set(number, [at, length])
  }
  finish(
    joined: JoinedStories,
    sections: readonly { readonly to: number; readonly codes: Codes }[],
    data: Bytes,
    details?: Uint8Array,
  ): Uint8Array {
    const main = new Bytes().fillTo(textAt).add(joined.text),
      fileAt = (cp: number): number => textAt + 2 * cp,
      seds = sections.map(({ codes }) => {
        const at = main.toNext(2).length
        main.word(codes.length).add(codes)
        return [...two(0), ...four(at), ...two(0), ...four(-1)]
      })
    this.part('sections', plex([0, ...sections.map(({ to }) => to)], seds).done())
    const runs = joined.runs.map(({ from, to, codes }): Blob => ({
        from: fileAt(from),
        to: fileAt(to),
        bytes: runBlob(codes),
      })),
      paragraphs = joined.paragraphs.map(({ from, to, codes, style }): Blob => {
        const isLong = codes.length > mostInPage,
          far = isLong ? data.toNext(4).length : 0
        if (isLong) data.word(codes.length).add(codes)
        const own = isLong ? code(farParagraph, ...four(far)) : codes
        return { from: fileAt(from), to: fileAt(to), bytes: paragraphBlob(style, own) }
      }),
      end = fileAt(joined.length)
    for (const [name, blobs, entry] of [
      ['runs', runs, 1],
      ['paragraphs', paragraphs, 13],
    ] as const) {
      const { pages, starts } = pagesOf(blobs, entry),
        first = main.toNext(pageBytes).length / pageBytes
      for (const page of pages) main.add(page)
      this.part(
        name,
        plex(
          [...starts, end],
          pages.map((_, i) => four(first + i)),
        ).done(),
      )
    }
    this.part('pieces', new Bytes().byte(2).long(16).long(0).long(joined.length).word(0).long(textAt).word(0).done())
    this.#head(main, joined, end, data.length > 0)
    return writeCompound(
      new Map([
        ...(details === undefined ? [] : [[detailsPart, details] as const]),
        ['WordDocument', main.done()],
        ['1Table', this.#table.done()],
        ['Data', data.done()],
      ]),
      wordClass(),
    )
  }
  #head(main: Bytes, joined: JoinedStories, end: number, hasPictures: boolean): void {
    const words: readonly (readonly [number, number])[] = [
      [0, 0xa5ec],
      [2, 0x00c1],
      [6, 0x0409],
      [10, 0x12f0 | (hasPictures ? 8 : 0)],
      [12, 0x00bf],
      [32, 14],
      [60, 0x0409],
      [62, 22],
      [152, pairCount],
      [pairsAt + 8 * pairCount, 2],
      [pairsAt + 8 * pairCount + 2, 0x0101],
    ]
    for (const [at, value] of words) main.setWord(at, value)
    main.setLong(24, textAt)
    main.setLong(28, end)
    main.setLong(lengthsAt, main.length)
    stories.forEach((name, i) => {
      main.setLong(lengthsAt + 12 + 4 * i, joined.story(name).length)
    })
    for (const [index, [at, length]] of this.#places) {
      main.setLong(pairsAt + 8 * index, at)
      main.setLong(pairsAt + 8 * index + 4, length)
    }
  }
}
