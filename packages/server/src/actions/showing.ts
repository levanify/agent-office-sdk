import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, placeFrom, type Change, type ChangedPlace, type Place } from '@office/core'
import { readsTheSame } from '@office/draw'
import { restOf, restsOnFiles } from '../access/still-stands.ts'
import { dependentsSaid, everyDependent } from '../artifacts/linked-numbers.ts'
import { fileOf, type ReliedOn } from '../artifacts/marks.ts'
import type { HeldFile } from '../artifacts/held.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import type { Marks } from '../store/look.ts'
import type { Answer, Call } from './handler.ts'

const most = 40,
  mostInAll = 200,
  mostNotes = 100
const marksAt = (held: HeldFile, places: Iterable<string>): Readonly<Record<string, string>> => {
  const marks: Record<string, string> = {},
    markOf = held.file.marks()
  for (const place of places) {
    const mark = markOf(placeFrom(place))
    if (mark !== undefined) marks[place] = mark
  }
  return marks
}
export const marksOf = (held: HeldFile, places: Iterable<Place>): Marks => [
  { file: fileOf(held.key.artifact, held.key.branch), revision: held.revision, marks: marksAt(held, places) },
]
const entry = ({ shownAt, was, now, text, wrote }: ChangedPlace) => ({
  place: shownAt,
  ...(was === undefined ? {} : { was }),
  ...(now === undefined ? {} : { now }),
  ...(text === undefined ? {} : { text }),
  ...(wrote === undefined ? {} : { wrote }),
})
export interface Had {
  readonly read: ReadonlySet<string>
  readonly fitting: ReadonlyMap<string, string>
}
export interface Also {
  readonly id: string
  readonly place: string
}
export interface Moving {
  readonly opened: Opened
  readonly changes: readonly Change[]
  readonly had: Had
}
export function hadOf(call: Call, { row, held }: Opened, all: ReliedOn): Had {
  const here = fileOf(row.id, held.key.branch)
  return {
    read: new Set([row.id, here].flatMap((file) => [...(all.get(file)?.keys() ?? [])])),
    fitting: call.desk.looks.fitting(held, all.get(here)),
  }
}
export const knownBefore = Effect.fn('knownBefore')(function* (
  work: Work,
  call: Call,
  opened: Opened,
): Effect.fn.Return<Had, Trouble> {
  const all = yield* call.desk.looks.relied(work, { request: call.request, seen: call.seen, reliedOn: undefined })
  return isRefusal(all) ? { read: new Set(), fitting: new Map() } : hadOf(call, opened, all)
})
function whatMoved({ opened: { held }, changes, had: { read, fitting } }: Moving) {
  const each = changes.map((c) => held.file.changed(c.recorded, { read, most })),
    changed = new Map<string, ChangedPlace>(),
    errors = new Map(each.flatMap((e) => [...Map.groupBy(e.errors, (x) => x.place)])),
    notWritten = new Set(each.flatMap((e) => [...e.notWritten]))
  for (const p of each.flatMap((e) => e.places)) {
    const key = p.link ?? p.place,
      was = changed.get(key)?.was ?? p.was
    changed.set(key, { ...p, ...(was === undefined ? {} : { was }) })
  }
  const now = marksAt(held, fitting.keys()),
    again = [...fitting].flatMap(([place, mark]) =>
      readsTheSame(mark, now[place] ?? '') ? [] : [[place, now[place] ?? ''] as const],
    ),
    [only, ...more] = each,
    all = [...changed.values()]
  const marks: Marks = [
    {
      file: fileOf(held.key.artifact, held.key.branch),
      revision: held.revision,
      marks: {
        ...marksAt(
          held,
          all.map((p) => p.place),
        ),
        ...Object.fromEntries(again),
      },
      own: again.map(([place]) => place).filter((p) => !notWritten.has(p)),
    },
  ]
  return {
    entries: all.map(entry),
    errors: [...errors.values()].flat(),
    notes: each.flatMap((e) => e.notes),
    moved: more.length === 0 ? only?.moved : undefined,
    marks,
  }
}
interface Beside {
  readonly notes?: readonly string[]
  readonly files?: readonly string[]
}
export const doneWith = Effect.fn('doneWith')(function* (
  work: Work,
  all: readonly Moving[],
  body: Answer['body'],
  { notes: also = [], files = [] }: Beside = {},
): Effect.fn.Return<Answer, Trouble> {
  const each = all.map((m) => ({ file: m.opened.row, ...whatMoved(m) })),
    several = each.length > 1,
    moved = several ? undefined : each[0]?.moved,
    notes = each.flatMap(({ file, notes: its }) => its.map((n) => (several ? `${file.title}: ${n}` : n)))
  const ofFile = <Item extends object>(pick: (e: (typeof each)[number]) => readonly Item[]): readonly object[] =>
    each.flatMap((e) => pick(e).map((item) => (several ? { id: e.file.id, ...item } : item)))
  const changes = ofFile((e) => e.entries),
    errors = ofFile((e) => e.errors),
    left = Math.max(0, changes.length - mostInAll) + Math.max(0, errors.length - mostInAll),
    said = [
      ...(left === 0 ? [] : [`${left} more places are not listed here. Read the files before you say what they hold`]),
      ...also,
      ...notes,
    ].slice(0, mostNotes)
  const { dependents: others } = dependentsSaid(
      yield* everyDependent(
        work,
        all.filter((m) => m.opened.draft === undefined).map((m) => m.opened.held),
      ),
    ),
    whole: Answer['body'] = {
      ...body,
      ...(moved === undefined ? {} : { moved }),
      changes: changes.slice(0, mostInAll),
      errors: errors.slice(0, mostInAll),
      ...(others === undefined ? {} : { dependents: others }),
      ...(said.length === 0 ? {} : { notes: said }),
    },
    marks = each.flatMap((e) => e.marks)
  return {
    body: whole,
    marks,
    did: {
      rests: [
        ...all.map((m) => restOf(m.opened)),
        ...restsOnFiles([...(others?.files.map((f) => f.id) ?? []), ...files]),
      ],
      body: whole,
      marks,
    },
  }
})
