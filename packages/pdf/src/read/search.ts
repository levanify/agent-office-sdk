import { labels, letterWidth } from '../model/page-furniture.ts'
import { taking, readAs, isRefusal, refuse, type Refusal } from '@office/core'
import { quad, type Quad, type Glyph } from '../model/glyph.ts'
import { Result, Schema } from 'effect'
import { pageId } from '../model/outline.ts'
import type { Stories, Story } from '../model/text-box.ts'
import { contents } from '../file/content.ts'
import { letters } from '../file/letters.ts'
import { latin, unsupported, type Resolve } from '../file/objects.ts'
import type { Sheet } from '../file/page-tree.ts'
import { transform } from '../model/page-space.ts'

const pageNumber = Schema.optional(Schema.Int.check(Schema.isGreaterThan(0)))
const Search = taking({
  query: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(256), Schema.isPattern(/^[ -~]+$/)),
  first: pageNumber,
  last: pageNumber,
  caseSensitive: Schema.optional(Schema.Boolean),
})
export type Search = typeof Search.Type
export interface Match {
  readonly page: number
  readonly id: string
  readonly text: string
  readonly quads: readonly Quad[]
}

function logicalLines(
  story: Story | undefined,
  lines: readonly { readonly text: string; readonly glyphs: readonly Glyph[] }[],
) {
  if (story?.fit !== 'wrap') return lines
  const glyphs = lines.flatMap((line) => line.glyphs)
  let at = 0
  return story.text.split('\n').map((text) => {
    const start = at
    at += text.length
    return { text, glyphs: glyphs.slice(start, at) }
  })
}

export function search(
  pages: readonly Sheet[],
  resolve: Resolve,
  request: Search,
  stories: Stories,
): readonly Match[] | Refusal {
  const parsed = readAs(Search, request)
  if (Result.isFailure(parsed))
    return refuse('invalid', 'Choose a printable ASCII query of 1 to 256 characters and a valid page range')
  const { first = 1, last = pages.length, query, caseSensitive } = parsed.success
  if (last > pages.length || first > last) return refuse('invalid', 'Choose an ordered page range within the file')
  const fold = (value: string): string => (caseSensitive ? value : value.toLowerCase())
  const needle = fold(query),
    output: Match[] = []
  let remaining = 4 * 1024 * 1024,
    glyphs = 100000,
    positions = 50000
  for (let page = first; page <= last; page++) {
    const sheet = pages[page - 1]
    if (sheet === undefined) return unsupported()
    const stream = contents(sheet, resolve)
    if (isRefusal(stream)) return stream
    remaining -= stream.length
    if (remaining < 0) return unsupported()
    const lines = letters(sheet, resolve, latin(stream), glyphs)
    if (isRefusal(lines)) return lines
    for (const { text, x, y } of labels(sheet)) {
      glyphs -= text.length
      if (glyphs < 0) return unsupported()
      const plain = fold(text)
      for (let at = plain.indexOf(needle); at !== -1; at = plain.indexOf(needle, at + 1)) {
        positions -= needle.length
        if (output.length >= 10000 || positions < 0) return refuse('unsupported', 'Narrow the query or page range')
        const quads = Array.from(needle, (_, i): Quad => {
          const left = x + (at + i) * letterWidth,
            right = left + letterWidth
          return [left, y - 7.2, right, y - 7.2, right, y + 1.8, left, y + 1.8]
        })
        output.push({ page, id: sheet.id, text: text.slice(at, at + needle.length), quads })
      }
    }
    const matrix = transform(sheet, 1, 0, 0)
    for (const line of logicalLines(stories.get(pageId(sheet.id)), lines)) {
      const text = fold(line.text)
      glyphs -= text.length
      if (glyphs < 0) return unsupported()
      for (let at = text.indexOf(needle); at !== -1; at = text.indexOf(needle, at + 1)) {
        const end = at + needle.length
        const selected = line.glyphs.slice(at, end)
        if (
          !selected.every(
            (g) => g.left >= sheet.left && g.right <= sheet.right && g.bottom >= sheet.bottom && g.top <= sheet.top,
          )
        )
          continue
        positions -= needle.length
        if (output.length >= 10000 || positions < 0) return refuse('unsupported', 'Narrow the query or page range')
        output.push({ page, id: sheet.id, text: line.text.slice(at, end), quads: selected.map((g) => quad(matrix, g)) })
      }
    }
  }
  return output
}
