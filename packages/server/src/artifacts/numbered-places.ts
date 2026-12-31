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
const targets: ReadonlySet<string> = new Set([
  'at',
  'on',
  'slide',
  'slides',
  'shape',
  'source',
  'shapes',
  'picture',
  'table',
  'chart',
  'targets',
  'cell',
  'range',
  'from',
  'to',
  'after',
  'before',
  'place',
  'rows',
  'columns',
])
function* addresses(edit: Readonly<Record<string, unknown>>): Iterable<string> {
  for (const [field, entry] of Object.entries(edit)) {
    if (!targets.has(field) && field !== 'where' && field !== 'scope' && field !== 'builds') continue
    const entries: readonly unknown[] = Array.isArray(entry) ? entry : [entry]
    for (const value of entries) {
      if (typeof value === 'string') yield value
      else if (value !== null && typeof value === 'object') yield* addresses(Object.fromEntries(Object.entries(value)))
    }
  }
}
function observe(file: History, read: Sight, asked: readonly string[]): Position[] {
  const seen = new Map<string, Place>()
  for (const mark of read.marks) {
    const here = file.shownAt(placeFrom(mark))
    const at = here === undefined ? undefined : address(file.type, here)
    if (at === undefined || seen.has(at)) continue
    const key = file.placeOf(at)
    if (key !== undefined) seen.set(at, key)
  }
  if (file.type === 'spreadsheet' && file.clashes !== undefined) {
    const shown = read.marks.map((m) => ({ uses: placeFrom(m), what: 'content' as const }))
    for (const text of asked) {
      for (const at of ends(text)) {
        if (seen.has(at)) continue
        const key = file.placeOf(at)
        if (key !== undefined && file.clashes(shown, [{ writes: key, what: 'content' }]))
          seen.set(file.shownAt(key) ?? at, key)
      }
    }
  }
  return [...seen].map(([at, key]) => ({ at, key, number: read.number }))
}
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
        known: new Set(seen.filter((p) => follows(read, p) && file.shownAt(p.key) === p.at)),
      }))
      seen = file.asOf(last.revision, () => {
        const moved = seen.flatMap((p) => {
          if (!follows(read, p)) return [p]
          const at = file.shownAt(p.key)
          if (!known.has(p)) return [{ ...p, reported: at ?? 'deleted' }]
          return at === undefined ? [] : [{ at, key: p.key, number: last.number }]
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
  for (const { key, at, reported } of seen) {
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
  const asked = [...new Set(edits.flatMap((e) => [...addresses(e)]).filter((t) => address(file.type, t) !== undefined))]
  const onlyReadLater = !reads.some((read) => read.revision <= base)
  if (onlyReadLater) return () => []
  const seen = positions(file, reads, asked)
  if (seen.length === 0) return () => []
  const later = new Map(reads.filter((read) => !read.own && read.revision > base).map((r) => [r.number, r.revision]))
  const names = Map.groupBy(seen, (p) => p.at)
  const refusal = file.asOf(base, () => {
    for (const text of asked) {
      const at = address(file.type, text)
      if (at === undefined) continue
      for (const part of file.type === 'spreadsheet' ? ends(at) : [at]) {
        const now = file.placeOf(part),
          here = now === undefined ? part : (file.shownAt(now) ?? part)
        const was = names.get(here)?.find((p) => p.key !== now)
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
