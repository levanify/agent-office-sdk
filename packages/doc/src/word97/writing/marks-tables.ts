import { attribute, everyElement, type Element } from '@office/ooxml'
import type { JoinedStories } from './joined-stories.ts'
import { Bytes, four, plex, two, wordTable, type Codes } from './bytes.ts'
import type { OldWordFile } from './old-word-file.ts'
import { dateCodes, NameTable } from './run-codes.ts'
import type { Mark, Marks, NoteText, SharedWriting } from './shared-writing.ts'

interface Reach {
  readonly id: string
  readonly name: string
  readonly from: number
  readonly to: number
}
function reaches(marks: Marks, startOf: (story: string) => number | undefined): readonly Reach[] {
  return marks.all
    .flatMap(([id, { name, from, to }]: readonly [string, Mark]) => {
      const start = startOf(from.story)
      return start === undefined || to === undefined
        ? []
        : [{ id, name, from: start + from.at, to: start + Math.max(from.at, to.at) }]
    })
    .toSorted((a, b) => a.from - b.from)
}
function rangeTables(all: readonly Reach[], end: number): readonly [Uint8Array, Uint8Array] {
  const ends = all.map(({ to }, i) => ({ to, i })).toSorted((a, b) => a.to - b.to),
    places = new Map(ends.map(({ i }, at) => [i, at]))
  return [
    plex(
      [...all.map(({ from }) => from), end],
      all.map((_, i) => [...two(places.get(i) ?? 0), ...two(0)]),
    ).done(),
    plex([...ends.map(({ to }) => to), end]).done(),
  ]
}
export function writeBookmarks(
  file: OldWordFile,
  shared: SharedWriting,
  startOf: (story: string) => number | undefined,
  end: number,
): void {
  const seen = new Set<string>(),
    all = reaches(shared.bookmarks, startOf).filter(({ name }) => {
      const key = name.toLowerCase(),
        isNew = name !== '' && !seen.has(key)
      seen.add(key)
      return isNew
    })
  if (all.length === 0) return
  const [starts, ends] = rangeTables(all, end)
  file.part('bookmarkNames', wordTable(all.map(({ name }) => name)).done())
  file.part('bookmarkStarts', starts)
  file.part('bookmarkEnds', ends)
}
export function writeNotes(
  file: OldWordFile,
  joined: JoinedStories,
  kind: 'footnote' | 'endnote',
  notes: readonly NoteText[],
): void {
  if (notes.length === 0) return
  const { length } = joined.story('text'),
    texts = joined.story(`${kind}s`)
  file.part(
    `${kind}Marks`,
    plex(
      [...notes.map(({ at }) => at), length],
      notes.map(({ custom }) => two(custom ? 0 : 1)),
    ).done(),
  )
  file.part(`${kind}s`, plex([...texts.pages, texts.length]).done())
}
export function writeComments(
  file: OldWordFile,
  shared: SharedWriting,
  joined: JoinedStories,
  comments: ReadonlyMap<string, Element>,
): void {
  const used = shared.comments
  if (used.length === 0) return
  const authors = new NameTable([]),
    ranges = reaches(shared.commented, (story) => (story === 'text' ? 0 : undefined)).filter(({ id }) =>
      used.some((one) => one.id === id),
    ),
    tags = new Map(ranges.map(({ id }, i) => [id, i + 1])),
    texts = joined.story('comments'),
    { length } = joined.story('text'),
    dates: Codes[] = [],
    about = used.map(({ id }) => {
      const comment = comments.get(id),
        initials = (attribute(comment, 'w:initials') ?? '').slice(0, 9)
      dates.push([...dateCodes(attribute(comment, 'w:date')), ...Array.from({ length: 14 }, () => 0)])
      return new Bytes()
        .word(initials.length)
        .text(initials)
        .fillTo(20)
        .word(authors.of((attribute(comment, 'w:author') ?? 'Unknown').slice(0, 54)))
        .long(0)
        .long(tags.get(id) ?? -1)
        .done()
    })
  file.part('commentMarks', plex([...used.map(({ at }) => at), length], about).done())
  file.part('comments', plex([...texts.pages, texts.length]).done())
  const names = new Bytes()
  for (const name of authors.names) names.word(name.length).text(name)
  file.part('commentAuthors', names.done())
  file.own('commentDates', plex([], dates).done())
  if (ranges.length === 0) return
  const [starts, ends] = rangeTables(ranges, length),
    words = new Bytes().word(0xffff).word(ranges.length).word(10)
  for (const { id } of ranges)
    words
      .word(0)
      .word(0x0100)
      .add(four(tags.get(id) ?? 0))
      .long(-1)
  file.part('commentTags', words.done())
  file.part('commentStarts', starts)
  file.part('commentEnds', ends)
}
const fieldTables = [
  ['text', 'textFields'],
  ['headers', 'headerFields'],
  ['footnotes', 'footnoteFields'],
  ['comments', 'commentFields'],
  ['endnotes', 'endnoteFields'],
] as const
export function writeFields(file: OldWordFile, joined: JoinedStories): void {
  for (const [name, part] of fieldTables) {
    const { fields, length } = joined.story(name)
    if (fields.length === 0) continue
    file.own(
      part,
      plex(
        [...fields.map(({ at }) => at), length],
        fields.map(({ letter, about }) => [letter, about]),
      ).done(),
    )
  }
}
export const hasLetter = (tree: Element, name: string): boolean => {
  for (const one of everyElement(tree)) if (one.name === name) return true
  return false
}
