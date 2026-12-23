import { element, type Element } from '@office/ooxml'
import type { OldFile, StoryName } from './file-head.ts'
import { stories } from './file-head.ts'
import type { Losses } from './losses.ts'
import { dateOf } from './run-look.ts'
import { plexIn, wordsIn } from './stream.ts'

export interface Reach {
  readonly from: number
  readonly to: number
}
export const storyStart = ({ lengths }: OldFile, name: StoryName): number =>
  stories.slice(0, stories.indexOf(name)).reduce((sum, one) => sum + lengths[one], 0)
export function pagesOf(
  file: OldFile,
  name: StoryName,
  part: Parameters<OldFile['table']>[0],
  size = 0,
): readonly Reach[] {
  const plex = plexIn(file.table(part), size),
    start = storyStart(file, name),
    end = start + file.lengths[name]
  let read = start
  return Array.from({ length: plex.count }, (_, i) => {
    const from = Math.min(end, Math.max(read, start + (plex.at[i] ?? 0)))
    read = Math.min(end, Math.max(from, start + (plex.at[i + 1] ?? 0)))
    return { from, to: read }
  })
}
export interface NoteMark {
  readonly kind: 'footnote' | 'endnote'
  readonly id: number
  readonly own: boolean
}
export interface OldComment {
  readonly id: number
  readonly by: string
  readonly initials: string
  readonly at: string | undefined
  readonly text: Reach
}
export interface Marks {
  readonly notes: ReadonlyMap<number, NoteMark>
  readonly comments: ReadonlyMap<number, OldComment>
  readonly beside: ReadonlyMap<number, readonly Element[]>
  readonly notesText: Readonly<Record<NoteMark['kind'], readonly Reach[]>>
}
const firstNote = 2,
  mostMarks = 50_000
function noteMarks(file: OldFile): Pick<Marks, 'notes' | 'notesText'> {
  const out = new Map<number, NoteMark>()
  const kinds = [
    ['footnote', 'footnoteMarks', 'footnotes'],
    ['endnote', 'endnoteMarks', 'endnotes'],
  ] as const
  const [footnote = [], endnote = []] = kinds.map(([kind, marks, texts]) => {
    const plex = plexIn(file.table(marks), 2),
      pages = pagesOf(file, texts, texts).slice(0, Math.min(mostMarks, plex.count))
    pages.forEach((_, i) => {
      out.set(plex.at[i] ?? 0, { kind, id: firstNote + i, own: plex.data(i).word(0) === 0 })
    })
    return pages
  })
  return { notes: out, notesText: { footnote, endnote } }
}
const datesAt = 112
function comments(file: OldFile): ReadonlyMap<number, OldComment> {
  const plex = plexIn(file.table('commentMarks'), 30),
    texts = pagesOf(file, 'comments', 'comments'),
    authors: string[] = [],
    names = file.table('commentAuthors'),
    dates = file.tableAt(datesAt),
    out = new Map<number, OldComment>()
  for (let at = 0; names.holds(at, 2);) {
    const letters = names.word(at)
    if (!names.holds(at + 2, 2 * letters)) break
    authors.push(names.text(at + 2, letters))
    at += 2 + 2 * letters
  }
  for (let i = 0; i < Math.min(plex.count, mostMarks); i++) {
    const about = plex.data(i),
      text = texts[i]
    if (text === undefined) continue
    out.set(plex.at[i] ?? 0, {
      id: i,
      by: authors[about.word(20)] ?? 'Unknown',
      initials: about.text(2, Math.min(9, about.word(0))),
      at: dates.length === 18 * plex.count ? dateOf(dates.long(18 * i)) : undefined,
      text,
    })
  }
  return out
}
interface Stretch extends Reach {
  readonly number: number
}
function stretches(
  file: OldFile,
  starts: 'bookmarkStarts' | 'commentStarts',
  ends: 'bookmarkEnds' | 'commentEnds',
): readonly Stretch[] {
  const first = plexIn(file.table(starts), 4),
    last = plexIn(file.table(ends), 0)
  return Array.from({ length: Math.min(first.count, mostMarks) }, (_, number) => {
    const from = first.at[number] ?? 0
    return { number, from, to: Math.max(from, last.at[first.data(number).word(0)] ?? from) }
  })
}
function commentRanges(file: OldFile, all: ReadonlyMap<number, OldComment>): ReadonlyMap<number, Reach> {
  const plex = plexIn(file.table('commentMarks'), 30),
    tags = file.table('commentTags'),
    byTag = new Map<number, Stretch>()
  if (tags.length < 6) return new Map()
  for (const one of stretches(file, 'commentStarts', 'commentEnds')) {
    const at = 6 + 12 * one.number + 4
    if (tags.holds(at, 4)) byTag.set(tags.long(at), one)
  }
  return new Map(
    [...all.values()].flatMap(({ id }) => {
      const range = byTag.get(plex.data(id).long(26))
      return range === undefined ? [] : [[id, range] as const]
    }),
  )
}
export function marksIn(file: OldFile, losses: Losses): Marks {
  const { notes, notesText } = noteMarks(file),
    found = comments(file),
    beside = new Map<number, Element[]>(),
    most = stories.reduce((sum, name) => sum + file.lengths[name], 0)
  const put = (at: number, one: Element): void => {
    const cp = Math.min(at, Math.max(0, most - 1)),
      there = beside.get(cp)
    if (there === undefined) beside.set(cp, [one])
    else there.push(one)
  }
  for (const [id, { from, to }] of commentRanges(file, found)) {
    put(from, element('w:commentRangeStart', { 'w:id': id }))
    put(to, element('w:commentRangeEnd', { 'w:id': id }))
  }
  const names = wordsIn(file.table('bookmarkNames')),
    used = new Set<string>()
  for (const { number, from, to } of stretches(file, 'bookmarkStarts', 'bookmarkEnds')) {
    const name = names[number]
    if (name === undefined || name === '' || used.has(name.toLowerCase())) {
      losses.add('a bookmark without its own name')
      continue
    }
    used.add(name.toLowerCase())
    put(from, element('w:bookmarkStart', { 'w:id': number, 'w:name': name }))
    put(to, element('w:bookmarkEnd', { 'w:id': number }))
  }
  return { notes, comments: found, beside, notesText }
}
