import { placeFrom, refuse, type Place, type RawEdit, type Refusal } from '@office/core'
import type { OpenFile } from './open-file.ts'

export interface Sight {
  readonly revision: number
  readonly number: number
  readonly behind: bigint
  readonly marks: readonly string[]
  readonly own: boolean
}
interface History extends Pick<OpenFile, 'type' | 'placeOf' | 'shownAt'> {
  readonly clashes?: OpenFile['clashes']
  readonly asOf: <T>(at: number, read: () => T) => T
  readonly nameOf?: (place: Place) => string
}
interface Position {
  readonly reported?: string
  readonly at: string
  readonly key: Place
  readonly named?: true
  readonly only?: 'row' | 'column'
  readonly number: number
}
const follows = (look: Sight, p: Position) => (look.behind & (1n << BigInt(p.number))) !== 0n

function address(type: History['type'], text: string): string | undefined {
  if (type === 'deck') {
    const n = /^\s*slide\s+(\d+)\s*(?:\/|$)/i.exec(text)?.[1]
    return n === undefined ? undefined : 'Slide ' + Number(n)
  }
  if (type === 'document')
    return /^\s*((?:paragraph|table|section|footnote|endnote)\s+\d+)\b/i
      .exec(text)?.[1]
      ?.toLowerCase()
      .replace(/\s+/g, ' ')
  return type === 'spreadsheet' &&
    /(?:^|!)(?:[a-z]{1,3}\d+|\d+|[a-z]{1,3})(?::(?:[a-z]{1,3}\d+|\d+|[a-z]{1,3}))?$/i.test(text.replaceAll('$', ''))
    ? text
    : undefined
}
const words: ReadonlySet<string> = new Set([
  'text',
  'texts',
  'title',
  'content',
  'paragraph',
  'quote',
  'find',
  'replacement',
  'note',
  'notes',
  'description',
  'header',
  'footer',
  'named',
  'address',
  'as',
])
const namesOrRanges: ReadonlySet<string> = new Set([
  'name',
  'label',
  'labels',
  'outerLabels',
  'values',
  'series',
  'point',
  'rule',
  'rules',
  'x',
  'y',
])
function* stringsIn(value: unknown, field = ''): Iterable<readonly [string, string]> {
  if (typeof value === 'string') yield [field, value]
  else if (Array.isArray(value)) for (const one of value) yield* stringsIn(one, field)
  else if (typeof value === 'object' && value !== null && (field === '' || !('artifact' in value)))
    for (const [name, entry] of Object.entries(value))
      yield* stringsIn(entry, field === 'rule' || field === 'rules' ? field : name)
}
const sheetOf = (text: string): string => text.slice(0, text.lastIndexOf('!') + 1)
const mostInFormula = 8_192
function* cellsIn(formula: string, sheet: string): Iterable<string> {
  if (formula.length > mostInFormula) return
  const reference =
    /(?<![\p{L}\p{N}_.\]$])(?:(?:(?<!')'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(?:\$?[a-z]{1,3}\$?\d{1,7}(?::\$?[a-z]{1,3}\$?\d{1,7})?|\$?[a-z]{1,3}:\$?[a-z]{1,3}|\$?\d{1,7}:\$?\d{1,7})(?![\p{L}\p{N}_(!.])/giu
  for (const [found] of formula.replaceAll(/"(?:[^"]|"")*"/g, '""').matchAll(reference))
    yield found.includes('!') ? found : sheet + found
}
function* addresses(type: History['type'], edit: RawEdit): Iterable<string> {
  const all = [...stringsIn(edit)].filter(([field]) => !words.has(field)),
    isFormula = (text: string): boolean => type === 'spreadsheet' && text.startsWith('=')
  const target = all.find(([field, text]) => !namesOrRanges.has(field) && !isFormula(text) && text.includes('!'))
  for (const [field, text] of all) {
    if (isFormula(text)) yield* cellsIn(text, sheetOf(target?.[1] ?? ''))
    else if (!namesOrRanges.has(field) || (type === 'spreadsheet' && text.includes('!'))) yield text
  }
}
const counted = (type: History['type'], text: string): boolean =>
  type === 'document' &&
  !/^[a-z]_/.test(text) &&
  /\b(?:paragraph|table|section|picture|chart|footnote|endnote|contents|link)\s+\d+/i.test(text)
function observe(file: History, read: Sight, asked: readonly string[]): Position[] {
  const seen = new Map<string, Place>()
  for (const mark of read.marks) {
    const here = file.shownAt(placeFrom(mark))
    const at = here === undefined ? undefined : address(file.type, here)
    if (at === undefined || seen.has(at)) continue
    const key = file.placeOf(at)
    if (key !== undefined) seen.set(at, key)
  }
  const out: Position[] = [...seen].map(([at, key]) => ({ at, key, number: read.number }))
  if (file.clashes === undefined || file.type === 'deck') return out
  const { clashes } = file
  const shows = (key: string): boolean => clashes(shown, [{ writes: placeFrom(key), what: 'content' }])
  const shown = covering(read.marks).map((m) => ({ uses: placeFrom(m), what: 'content' as const }))
  if (file.type === 'document') {
    for (const text of asked) {
      const at = text.trim()
      if (address(file.type, at) !== undefined || seen.has(at)) continue
      const key = file.placeOf(at)
      if (key !== undefined && shows(key)) out.push({ at, key, number: read.number, named: true })
    }
    return out
  }
  const lines = linesOf(read.marks)
  for (const at of asked.flatMap(ends)) {
    const key = seen.has(at) ? undefined : file.placeOf(at)
    if (key === undefined) continue
    const [sheet, rows, columns] = key.split('/')
    const row = shows(key) || lines.columns.some((c) => shows(`${sheet}/${rows}/${c}`))
    const column = shows(key) || lines.rows.some((l) => shows(`${sheet}/${l}/${columns}`))
    if (row || column)
      out.push({
        at: file.shownAt(key) ?? at,
        key,
        number: read.number,
        ...(row && column ? {} : { only: row ? ('row' as const) : ('column' as const) }),
      })
  }
  return out
}
function covering(marks: readonly string[]): readonly string[] {
  const wide = marks.filter((m) => {
    const [, rows = '', columns = '', more] = m.split('/')
    return more === undefined && (isWide(rows) || isWide(columns))
  })
  return wide.length > 0 ? wide : marks
}
function linesOf(marks: readonly string[]): { readonly rows: readonly string[]; readonly columns: readonly string[] } {
  const parts = covering(marks)
    .map((m) => m.split('/'))
    .filter((p) => p.length === 3)
  return { rows: [...new Set(parts.map((p) => p[1] ?? ''))], columns: [...new Set(parts.map((p) => p[2] ?? ''))] }
}
const isWide = (span: string): boolean => {
  const [first, last] = span.split(':')
  return first !== last
}
const isSame = ({ key, only }: Position, now: Place | undefined): boolean =>
  only === undefined || now === undefined
    ? key === now
    : key.split('/')[only === 'row' ? 1 : 2] === now.split('/')[only === 'row' ? 1 : 2]
function stillKnown(before: Position, shown: Position['only']): readonly Position[] {
  if (shown === undefined || shown === before.only) return []
  return [{ ...before, only: shown === 'row' ? 'column' : 'row' }]
}
function askedBefore(file: History, reads: readonly Sight[], asked: readonly string[]): readonly (readonly string[])[] {
  if (file.type !== 'spreadsheet') return reads.map(() => asked)
  let now = asked
  const out: (readonly string[])[] = []
  for (const read of reads.toReversed()) {
    out.unshift(now)
    if (!read.own || read.revision === 0) continue
    const keys = file.asOf(read.revision, () => now.flatMap(ends).flatMap((at) => file.placeOf(at) ?? []))
    const before = file.asOf(read.revision - 1, () => keys.flatMap((key) => file.shownAt(key) ?? []))
    now = [...new Set([...now, ...before])]
  }
  return out
}
function positions(file: History, reads: readonly Sight[], asked: readonly string[]): Position[] {
  let seen: Position[] = []
  const wanted = askedBefore(file, reads, asked)
  for (let i = 0; i < reads.length; i++) {
    const read = reads[i]
    if (read === undefined) continue
    if (!read.own) {
      const more = file.asOf(read.revision, () => observe(file, read, wanted[i] ?? asked))
      const shown = new Map(more.map((p) => [p.at, p.only]))
      seen = seen
        .flatMap((p) => (shown.has(p.at) && follows(read, p) ? stillKnown(p, shown.get(p.at)) : [p]))
        .concat(more)
    } else if (read.revision > 0) {
      let last = read
      const marks = new Set(read.marks)
      for (
        let next = reads[i + 1];
        next?.own === true && next.revision === last.revision + 1 && (next.behind & (1n << BigInt(last.number))) !== 0n;
        next = reads[i + 1]
      ) {
        i++
        last = next
        for (const mark of next.marks) marks.add(mark)
      }
      const { added, known } = file.asOf(read.revision - 1, () => ({
        added: [...marks].filter((m) => file.shownAt(placeFrom(m)) === undefined),
        known: new Set(
          seen.filter(
            (p) => follows(read, p) && (p.named === true ? file.placeOf(p.at) === p.key : file.shownAt(p.key) === p.at),
          ),
        ),
      }))
      seen = file.asOf(last.revision, () => {
        const moved = seen.flatMap((p) => {
          if (!follows(read, p)) return [p]
          if (p.named === true) {
            const key = known.has(p) ? file.placeOf(p.at) : p.key
            return key === undefined ? [] : [{ ...p, key, number: known.has(p) ? last.number : p.number }]
          }
          const at = file.shownAt(p.key)
          if (!known.has(p)) return [{ ...p, reported: at ?? 'deleted' }]
          return at === undefined ? [] : [{ ...p, at, number: last.number }]
        })
        const occupied = new Set(moved.map((p) => p.at))
        return moved.concat(observe(file, { ...last, marks: added }, []).filter((p) => !occupied.has(p.at)))
      })
    }
  }
  return seen
}
function movements(file: History, seen: readonly Position[]): string[] {
  const moved = new Map<string, string>()
  for (const { key, at, reported, named, only } of seen) {
    if (named === true || only !== undefined) continue
    const now = file.shownAt(key) ?? 'deleted'
    if (now !== at && now !== reported) moved.set(at, now)
  }
  const entries = [...moved].sort(([a], [b]) => a.localeCompare(b, 'en', { numeric: true })),
    notes: string[] = []
  for (let i = 0; i < entries.length; i++) {
    const [from, to] = entries[i] ?? ['', '']
    const n = Number(from.split(' ')[1]),
      m = Number(to.split(' ')[1])
    let steps = 0
    if (from.startsWith('Slide ') && to.startsWith('Slide ')) {
      while (moved.get('Slide ' + (n + steps + 1)) === 'Slide ' + (m + steps + 1)) steps++
    }
    notes.push(
      steps === 0
        ? from + ' is now ' + to + '.'
        : 'Slides ' + n + '–' + (n + steps) + ' are now ' + m + '–' + (m + steps) + '.',
    )
    i += steps
  }
  return notes.length > 6 ? [...notes.slice(0, 5), 'Other positions moved too. Read the file again.'] : notes
}
export function checkOrder(
  file: History,
  reads: readonly Sight[],
  base: number,
  edits: readonly RawEdit[],
): Refusal | (() => string[]) {
  const asked = [...new Set(edits.flatMap((e) => [...addresses(file.type, e)]))].filter(
    (text) => address(file.type, text) !== undefined || counted(file.type, text),
  )
  const onlyReadLater = !reads.some((read) => read.revision <= base)
  if (onlyReadLater) return () => []
  const seen = positions(file, reads, asked)
  if (seen.length === 0) return () => []
  const later = new Map(reads.filter((read) => !read.own && read.revision > base).map((r) => [r.number, r.revision]))
  const names = Map.groupBy(seen, (p) => p.at)
  const label = (key: Place) => file.nameOf?.(key) ?? key
  const moved = file.asOf(base, () => {
    for (const text of asked) {
      const at = address(file.type, text) ?? text.trim()
      for (const part of file.type === 'spreadsheet' ? ends(at) : [at]) {
        const now = file.placeOf(part),
          here = now === undefined || counted(file.type, at) ? part : (file.shownAt(now) ?? part)
        const was = names.get(here)?.find((p) => !isSame(p, now))
        if (was !== undefined)
          return {
            text,
            here,
            was,
            now,
            place: file.shownAt(was.key),
            means: now === undefined ? '' : label(now),
            meant: label(was.key),
          }
      }
    }
    return undefined
  })
  if (moved === undefined) return () => movements(file, seen)
  const readAt = later.get(moved.was.number)
  const says =
    readAt === undefined
      ? movedSince(file.type, moved)
      : twoMeanings(file.type, moved, base, { at: readAt, meant: file.asOf(readAt, () => label(moved.was.key)) })
  return refuse('changed_since', says)
}
interface Moved {
  readonly text: string
  readonly here: string
  readonly was: Position
  readonly now: Place | undefined
  readonly place: string | undefined
  readonly means: string
  readonly meant: string
}
function eitherOf({ text, was, now }: Moved): string {
  const tail = text.slice(text.split('/')[0]?.length ?? 0)
  return now === undefined ? was.key + tail : was.key + tail + ' or ' + now + tail + ', whichever you mean'
}
function twoMeanings(
  type: History['type'],
  moved: Moved,
  base: number,
  read: { readonly at: number; readonly meant: string },
): string {
  const { here, means, now } = moved
  return type === 'deck' && now !== undefined
    ? `${here} is ${means} in revision ${base}, which you sent, and ${read.meant} in revision ${read.at}, which you read. Nothing changed. Use ${eitherOf(moved)}.`
    : `${here} is another ${type === 'spreadsheet' ? 'cell' : 'place'} in revision ${base}, which you sent, than in revision ${read.at}, which you read. Nothing changed. Send the revision that you mean.`
}
function movedSince(type: History['type'], moved: Moved): string {
  const { here, place, now, means, meant } = moved
  if (type === 'spreadsheet')
    return `${here} ${place === undefined ? 'was deleted' : 'has moved to ' + place}. Nothing changed. Read the cells again.`
  const next = now === undefined ? 'no longer exists' : 'now means ' + means
  const hint = type === 'deck' && place !== undefined ? `Use ${eitherOf(moved)}.` : 'Read the changed places again.'
  return `${here} was ${meant}, now ${place ?? 'deleted'}. ${here} ${next}. Nothing changed. ${hint}`
}
function ends(at: string): string[] {
  const split = at.lastIndexOf('!') + 1,
    [first, last] = at.slice(split).split(':'),
    sheet = at.slice(0, split)
  return first === undefined || last === undefined ? [at] : [at, sheet + first, sheet + last]
}
