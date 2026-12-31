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
])
const namesOrRanges: ReadonlySet<string> = new Set([
  'name',
  'label',
  'labels',
  'outerLabels',
  'values',
  'series',
  'point',
  'x',
  'y',
])
function* stringsIn(value: unknown, field = ''): Iterable<readonly [string, string]> {
  if (typeof value === 'string') yield [field, value]
  else if (Array.isArray(value)) for (const one of value) yield* stringsIn(one, field)
  else if (typeof value === 'object' && value !== null && (field === '' || !('artifact' in value)))
    for (const [name, entry] of Object.entries(value)) yield* stringsIn(entry, name)
}
const sheetOf = (text: string): string => text.slice(0, text.lastIndexOf('!') + 1)
function* cellsIn(formula: string, sheet: string): Iterable<string> {
  const code = formula.replaceAll(/"(?:[^"]|"")*"/g, '""')
  for (const [ref] of code.matchAll(
    /(?<![\w.\]])(?:(?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?\$?[a-z]{1,3}\$?\d{1,7}(?::\$?[a-z]{1,3}\$?\d{1,7})?(?![\w(!.])/giu,
  ))
    yield ref.includes('!') ? ref : sheet + ref
}
function* addresses(type: History['type'], edit: RawEdit): Iterable<string> {
  const all = [...stringsIn(edit)]
  const sheet = all.map(([, text]) => sheetOf(text)).find((s) => s !== '') ?? ''
  for (const [field, text] of all) {
    if (type === 'spreadsheet' && text.startsWith('=')) yield* cellsIn(text, sheet)
    else if (!words.has(field) && (!namesOrRanges.has(field) || (type === 'spreadsheet' && text.includes('!'))))
      yield text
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
  const shown = read.marks.map((m) => ({ uses: placeFrom(m), what: 'content' as const }))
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
function linesOf(marks: readonly string[]): { readonly rows: readonly string[]; readonly columns: readonly string[] } {
  const parts = marks.map((m) => m.split('/')).filter((p) => p.length === 3)
  const wide = parts.filter(([, rows = '', columns = '']) => isWide(rows) || isWide(columns))
  const kept = wide.length > 0 ? wide : parts
  return { rows: [...new Set(kept.map((p) => p[1] ?? ''))], columns: [...new Set(kept.map((p) => p[2] ?? ''))] }
}
const isWide = (span: string): boolean => {
  const [first, last] = span.split(':')
  return first !== last
}
const isSame = ({ key, only }: Position, now: Place | undefined): boolean =>
  only === undefined || now === undefined
    ? key === now
    : key.split('/')[only === 'row' ? 1 : 2] === now.split('/')[only === 'row' ? 1 : 2]
function positions(file: History, reads: readonly Sight[], asked: readonly string[]): Position[] {
  let seen: Position[] = []
  for (let i = 0; i < reads.length; i++) {
    const read = reads[i]
    if (read === undefined) continue
    if (!read.own) {
      const more = file.asOf(read.revision, () => observe(file, read, asked))
      const shown = new Set(more.map((p) => p.at))
      seen = seen.filter((p) => !shown.has(p.at) || !follows(read, p)).concat(more)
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
  const refusal = file.asOf(base, () => {
    for (const text of asked) {
      const at = address(file.type, text) ?? text.trim()
      for (const part of file.type === 'spreadsheet' ? ends(at) : [at]) {
        const now = file.placeOf(part),
          here = now === undefined || counted(file.type, at) ? part : (file.shownAt(now) ?? part)
        const was = names.get(here)?.find((p) => !isSame(p, now))
        if (was === undefined) continue
        const label = (key: Place) => file.nameOf?.(key) ?? key
        const readAt = later.get(was.number)
        const tail = text.slice(text.split('/')[0]?.length ?? 0)
        const either =
          now === undefined ? was.key + tail : was.key + tail + ' or ' + now + tail + ', whichever you mean'
        if (readAt !== undefined) {
          const means =
            here + ' is another ' + (file.type === 'spreadsheet' ? 'cell' : 'place') + ' in revision ' + base
          return refuse(
            'changed_since',
            file.type === 'deck' && now !== undefined
              ? `${here} is ${label(now)} in revision ${base}, which you sent, and ${file.asOf(readAt, () => label(was.key))} in revision ${readAt}, which you read. Nothing changed. Use ${either}.`
              : `${means}, which you sent, than in revision ${readAt}, which you read. Nothing changed. Send the revision that you mean.`,
          )
        }
        const then = file.shownAt(was.key)
        if (file.type === 'spreadsheet')
          return refuse(
            'changed_since',
            `${here} ${then === undefined ? 'was deleted' : 'has moved to ' + then}. Nothing changed. Read the cells again.`,
          )
        const next = now === undefined ? 'no longer exists' : 'now means ' + label(now)
        const hint = file.type === 'deck' && then !== undefined ? `Use ${either}.` : 'Read the changed places again.'
        return refuse(
          'changed_since',
          `${here} was ${label(was.key)}, now ${then ?? 'deleted'}. ${here} ${next}. Nothing changed. ${hint}`,
        )
      }
    }
    return undefined
  })
  return refusal ?? (() => movements(file, seen))
}
function ends(at: string): string[] {
  const split = at.lastIndexOf('!') + 1,
    [first, last] = at.slice(split).split(':'),
    sheet = at.slice(0, split)
  return first === undefined || last === undefined ? [at] : [at, sheet + first, sheet + last]
}
