import { isRefusal, refuse, type Refusal } from '@office/core'
import type { Matrix } from '@office/draw'
import { z } from 'zod'
import { pageId } from '../model/outline.ts'
import type { Stories, Story } from '../model/text-box.ts'
import { contents } from '../file/content.ts'
import { letters, type Glyph } from '../file/letters.ts'
import { latin, unsupported, type Resolve } from '../file/objects.ts'
import type { Sheet } from '../file/page-tree.ts'
import { transform } from '../layout/navigation.ts'

const pageNumber = z.int().positive().optional()
const Search = z.strictObject({ query: z.string().min(1).max(256).regex(/^[ -~]+$/), first: pageNumber, last: pageNumber, caseSensitive: z.boolean().optional() })
export type Search = z.infer<typeof Search>
type Quad = readonly [number, number, number, number, number, number, number, number]
export interface Match { readonly page: number; readonly id: string; readonly text: string; readonly quads: readonly Quad[] }

function quad([a, b, c, d, e, f]: Matrix, { left, top, right, bottom }: Glyph): Quad {
  const point = (x: number, y: number): readonly [number, number] => [a * x + c * y + e, b * x + d * y + f]
  return [...point(left, top), ...point(right, top), ...point(right, bottom), ...point(left, bottom)]
}

function logicalLines(story: Story | undefined, lines: readonly { readonly text: string; readonly glyphs: readonly Glyph[] }[]) {
  if (story?.fit !== 'wrap') return lines
  const glyphs = lines.flatMap((line) => line.glyphs)
  let at = 0
  return story.text.split('\n').map((text) => {
    const start = at
    at += text.length
    return { text, glyphs: glyphs.slice(start, at) }
  })
}

export function search(pages: readonly Sheet[], resolve: Resolve, request: Search, stories: Stories): readonly Match[] | Refusal {
  const parsed = Search.safeParse(request)
  if (!parsed.success) return refuse('invalid', 'Choose a printable ASCII query of 1 to 256 characters and a valid page range')
  const { first = 1, last = pages.length, query, caseSensitive } = parsed.data
  if (last > pages.length || first > last) return refuse('invalid', 'Choose an ordered page range within the file')
  const fold = (value: string): string => caseSensitive ? value : value.toLowerCase()
  const needle = fold(query), output: Match[] = []
  let remaining = 4 * 1024 * 1024, glyphs = 100000, positions = 50000
  for (let page = first; page <= last; page++) {
    const sheet = pages[page - 1]
    if (sheet === undefined) return unsupported()
    const stream = contents(sheet, resolve)
    if (isRefusal(stream)) return stream
    remaining -= stream.length
    if (remaining < 0) return unsupported()
    const lines = letters(sheet, resolve, latin(stream), glyphs)
    if (isRefusal(lines)) return lines
    const matrix = transform(sheet, 1, 0, 0)
    for (const line of logicalLines(stories.get(pageId(sheet.id)), lines)) {
      const text = fold(line.text)
      glyphs -= text.length
      for (let at = text.indexOf(needle); at !== -1; at = text.indexOf(needle, at + 1)) {
        positions -= needle.length
        if (output.length >= 10000 || positions < 0) return refuse('unsupported', 'Narrow the query or page range')
        const end = at + needle.length
        output.push({ page, id: sheet.id, text: line.text.slice(at, end), quads: line.glyphs.slice(at, end).map((g) => quad(matrix, g)) })
      }
    }
  }
  return output
}
