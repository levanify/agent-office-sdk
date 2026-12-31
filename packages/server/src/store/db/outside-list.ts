import type { DatabaseTrouble } from './trouble.ts'
import { createHash } from 'node:crypto'
import { appendFile, mkdir, open, readFile, rename, writeFile } from 'node:fs/promises'
import { dirname } from 'node:path'
import { Effect, Result, Schema, Stream } from 'effect'
import { readAs } from '@office/core'
import type { Bucket } from './bucket.ts'
import { ifThere } from './if-there.ts'

export const Taken = Schema.Struct({
  what: Schema.Literals([
    'deleted',
    'moved',
    'back',
    'grant',
    'role',
    'restricted',
    'file_moved',
    'file',
    'begins',
    'gap',
  ]),
  organisation: Schema.String,
  about: Schema.String,
  whose: Schema.NullOr(Schema.String),
  role: Schema.NullOr(Schema.Finite),
  at: Schema.String,
})
export type Taken = typeof Taken.Type
export const Last = Schema.Struct({ number: Schema.Finite, print: Schema.String })
export type Last = typeof Last.Type
const Entry = Schema.Struct({ number: Schema.Finite, before: Schema.String, ...Taken.fields, print: Schema.String })
export type Entry = typeof Entry.Type

export type Doubt = 'no list' | 'another list' | 'a gap' | 'no end' | 'end not known'
export interface Since {
  readonly entries: readonly Entry[]
  readonly last: Entry | undefined
  readonly doubts: readonly Doubt[]
}
export interface OutsidePlace {
  readonly list: string
  readonly number: string
  readonly bucket?: Bucket
}
export interface OutsideList {
  readonly add: (taken: readonly Taken[], known: Last) => Effect.Effect<Last, DatabaseTrouble>
  readonly since: (known: Last) => Effect.Effect<Since, DatabaseTrouble>
  readonly lastOfEach: () => Effect.Effect<readonly Entry[], DatabaseTrouble>
}

const printOf = ({ number, before, what, organisation, about, whose, role, at }: Omit<Entry, 'print'>): string =>
  createHash('sha256')
    .update(JSON.stringify([number, before, what, organisation, about, whose, role, at]))
    .digest('hex')
function inLine(line: string): unknown {
  try {
    return Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(line))
  } catch (error) {
    if (error instanceof SyntaxError) return undefined
    throw error
  }
}
function entryIn(line: string): readonly Entry[] {
  const read = readAs(Entry, inLine(line))
  return Result.isSuccess(read) && printOf(read.success) === read.success.print ? [read.success] : []
}
const entriesOf = (text: string): readonly Entry[] =>
  text.split('\n').flatMap((line) => (line === '' ? [] : entryIn(line)))
const isOfOrganisation = ({ what }: Entry): boolean => what === 'deleted' || what === 'moved' || what === 'back'
const numberIn = (text: string | undefined): number | undefined =>
  text !== undefined && /^\d+\n?$/.test(text) ? Number(text) : undefined
interface End {
  readonly last: Entry | undefined
  readonly isCutOff: boolean
}
interface Kept {
  readonly entriesFrom: (number: number) => Effect.Effect<readonly Entry[], DatabaseTrouble>
  readonly entriesOfOrganisations: () => Effect.Effect<readonly Entry[], DatabaseTrouble>
  readonly endFrom: (number: number) => Effect.Effect<End, DatabaseTrouble>
  readonly append: (entries: readonly Entry[], isCutOff: boolean) => Effect.Effect<void, DatabaseTrouble>
  readonly noted: () => Effect.Effect<number | undefined, DatabaseTrouble>
  readonly note: (number: number) => Effect.Effect<void, DatabaseTrouble>
}
const linesOf = (entries: readonly Entry[]): string => `${entries.map((e) => JSON.stringify(e)).join('\n')}\n`

const longest = 65_536
const endOf = (list: string): Effect.Effect<End> =>
  Effect.acquireUseRelease(
    ifThere(() => open(list, 'r')),
    (file) =>
      file === undefined
        ? Effect.succeed({ last: undefined, isCutOff: false })
        : Effect.promise(async () => {
            const { size } = await file.stat(),
              least = Math.min(size, longest),
              { buffer, bytesRead } = await file.read(Buffer.alloc(least), 0, least, Math.max(0, size - longest)),
              text = buffer.toString('utf8', 0, bytesRead)
            return { last: text.split('\n').flatMap(entryIn).at(-1), isCutOff: text !== '' && !text.endsWith('\n') }
          }),
    (file) => Effect.promise(async () => file?.close()),
  )
function onDisk({ list, number }: OutsidePlace): Kept {
  const all = (): Effect.Effect<readonly Entry[], DatabaseTrouble> =>
    Effect.gen(function* () {
      return entriesOf((yield* ifThere(() => readFile(list, 'utf8'))) ?? '')
    })
  return {
    entriesFrom: all,
    entriesOfOrganisations: () =>
      Effect.gen(function* () {
        return (yield* all()).filter(isOfOrganisation)
      }),
    endFrom: () => endOf(list),
    append: (entries, isCutOff) =>
      Effect.gen(function* () {
        yield* Effect.promise(() => mkdir(dirname(list), { recursive: true }))
        yield* Effect.promise(() =>
          appendFile(list, `${isCutOff ? '\n' : ''}${linesOf(entries)}`, { flush: true, mode: 0o600 }),
        )
      }),
    noted: () =>
      Effect.gen(function* () {
        return numberIn(yield* ifThere(() => readFile(number, 'utf8')))
      }),
    note: (last) =>
      Effect.gen(function* () {
        yield* Effect.promise(() => mkdir(dirname(number), { recursive: true }))
        yield* Effect.promise(() => writeFile(`${number}.part`, `${last}\n`, { flush: true }))
        yield* Effect.promise(() => rename(`${number}.part`, number))
      }),
  }
}
const digits = 15,
  readAtOnce = 20,
  ofOrganisation = '-organisation'
function inBucket(bucket: Bucket, { list, number }: OutsidePlace): Kept {
  const placed = (its: number): string => `${list}${String(its).padStart(digits, '0')}`
  const textAt = (key: string): Effect.Effect<string | undefined, DatabaseTrouble> =>
    Effect.gen(function* () {
      const bytes = yield* bucket.read(key)
      return bytes === undefined ? undefined : Buffer.from(bytes).toString('utf8')
    })
  const keysAfter = (after?: string): Effect.Effect<readonly string[], DatabaseTrouble> =>
    Effect.gen(function* () {
      return (yield* Stream.runCollect(bucket.list(list, after))).map(({ key }) => key)
    })
  const keysFrom = (its: number): Effect.Effect<readonly string[], DatabaseTrouble> =>
    Effect.gen(function* () {
      const keys = yield* keysAfter(placed(its))
      return keys.length === 0 ? yield* keysAfter() : keys
    })
  const entriesAt = (keys: readonly string[]): Effect.Effect<readonly Entry[], DatabaseTrouble> =>
    Effect.gen(function* () {
      const texts: string[] = []
      for (let from = 0; from < keys.length; from += readAtOnce)
        texts.push(
          ...(yield* Effect.all(
            keys.slice(from, from + readAtOnce).map((key) =>
              Effect.gen(function* () {
                return (yield* textAt(key)) ?? ''
              }),
            ),
            { concurrency: 'unbounded' },
          )),
        )
      return texts.flatMap(entriesOf)
    })
  return {
    entriesFrom: (its) =>
      Effect.gen(function* () {
        return yield* entriesAt(yield* keysFrom(its))
      }),
    entriesOfOrganisations: () =>
      Effect.gen(function* () {
        return (yield* entriesAt((yield* keysAfter()).filter((key) => key.endsWith(ofOrganisation)))).filter(
          isOfOrganisation,
        )
      }),
    endFrom: (its) =>
      Effect.gen(function* () {
        return { last: (yield* entriesAt((yield* keysFrom(its)).slice(-1))).at(-1), isCutOff: false }
      }),
    append: (entries) =>
      Effect.gen(function* () {
        const last = entries.at(-1)
        if (last !== undefined)
          yield* bucket.write(
            `${placed(last.number)}-${last.print.slice(0, 16)}${entries.some(isOfOrganisation) ? ofOrganisation : ''}`,
            linesOf(entries),
          )
      }),
    noted: () =>
      Effect.gen(function* () {
        return numberIn(yield* textAt(number))
      }),
    note: (last) => bucket.write(number, `${last}\n`),
  }
}
const keptAt = (place: OutsidePlace): Kept =>
  place.bucket === undefined ? onDisk(place) : inBucket(place.bucket, place)
const add = Effect.fn('add')(function* (
  kept: Kept,
  taken: readonly Taken[],
  known: Last,
): Effect.fn.Return<Last, DatabaseTrouble> {
  const { last, isCutOff } = yield* kept.endFrom(known.number),
    highest = Math.max(last?.number ?? 0, known.number, (yield* kept.noted()) ?? 0),
    isWhole = last !== undefined && last.number === highest
  if (isWhole && taken.length === 0) return known
  const first: Taken = {
      what: highest === 0 ? 'begins' : 'gap',
      organisation: '',
      about: '',
      whose: null,
      role: null,
      at: new Date().toISOString(),
    },
    entries: Entry[] = []
  for (const its of isWhole ? taken : [first, ...taken]) {
    const { number: n, print: before } = entries.at(-1) ?? { number: highest, print: last?.print ?? '' },
      entry = { number: n + 1, before, ...its }
    entries.push({ ...entry, print: printOf(entry) })
  }
  yield* kept.append(entries, isCutOff)
  const end = entries.at(-1) ?? known
  yield* kept.note(end.number)
  return { number: end.number, print: end.print }
})
const since = Effect.fn('since')(function* (kept: Kept, known: Last): Effect.fn.Return<Since, DatabaseTrouble> {
  const all = yield* kept.entriesFrom(known.number),
    last = all.at(-1),
    noted = yield* kept.noted(),
    entries = all.filter((e) => e.number > known.number),
    doubts = new Set<Doubt>()
  if (last === undefined) return { entries, last, doubts: ['no list'] }
  if (known.number > 0 && !all.some((e) => e.number === known.number && e.print === known.print))
    doubts.add('another list')
  let before = known
  for (const entry of entries) {
    if (
      entry.what === 'gap' ||
      entry.number !== before.number + 1 ||
      (before.number > 0 && entry.before !== before.print)
    )
      doubts.add('a gap')
    before = entry
  }
  if (noted === undefined) doubts.add('end not known')
  else if (noted > last.number) doubts.add('no end')
  return { entries, last, doubts: [...doubts] }
})
export const outsideListIn = (place: OutsidePlace): OutsideList => {
  const kept = keptAt(place)
  return {
    add: (taken, known) => add(kept, taken, known),
    since: (known) => since(kept, known),
    lastOfEach: () =>
      Effect.gen(function* () {
        return [...new Map((yield* kept.entriesOfOrganisations()).map((e) => [e.organisation, e])).values()]
      }),
  }
}
