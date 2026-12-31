import { createHash } from 'node:crypto'
import { appendFile, mkdir, open, readFile, rename, writeFile } from 'node:fs/promises'
import { dirname } from 'node:path'
import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import type { Bucket } from './bucket.ts'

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
  readonly add: (taken: readonly Taken[], known: Last) => Promise<Last>
  readonly since: (known: Last) => Promise<Since>
  readonly lastOfEach: () => Promise<readonly Entry[]>
}

const printOf = ({ number, before, what, organisation, about, whose, role, at }: Omit<Entry, 'print'>): string =>
  createHash('sha256')
    .update(JSON.stringify([number, before, what, organisation, about, whose, role, at]))
    .digest('hex')
const orNothing = (error: unknown): undefined => {
  if (typeof error === 'object' && error !== null && 'code' in error && error.code === 'ENOENT') return undefined
  throw error
}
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
  readonly entriesFrom: (number: number) => Promise<readonly Entry[]>
  readonly entriesOfOrganisations: () => Promise<readonly Entry[]>
  readonly endFrom: (number: number) => Promise<End>
  readonly append: (entries: readonly Entry[], isCutOff: boolean) => Promise<void>
  readonly noted: () => Promise<number | undefined>
  readonly note: (number: number) => Promise<void>
}
const linesOf = (entries: readonly Entry[]): string => `${entries.map((e) => JSON.stringify(e)).join('\n')}\n`

const longest = 65_536
async function endOf(list: string): Promise<End> {
  const file = await open(list, 'r').catch(orNothing)
  if (file === undefined) return { last: undefined, isCutOff: false }
  try {
    const { size } = await file.stat(),
      { buffer, bytesRead } = await file.read(
        Buffer.alloc(Math.min(size, longest)),
        0,
        Math.min(size, longest),
        Math.max(0, size - longest),
      ),
      text = buffer.toString('utf8', 0, bytesRead)
    return { last: text.split('\n').flatMap(entryIn).at(-1), isCutOff: text !== '' && !text.endsWith('\n') }
  } finally {
    await file.close()
  }
}
function onDisk({ list, number }: OutsidePlace): Kept {
  const all = async (): Promise<readonly Entry[]> => entriesOf((await readFile(list, 'utf8').catch(orNothing)) ?? '')
  return {
    entriesFrom: all,
    entriesOfOrganisations: async () => (await all()).filter(isOfOrganisation),
    endFrom: () => endOf(list),
    append: async (entries, isCutOff) => {
      await mkdir(dirname(list), { recursive: true })
      await appendFile(list, `${isCutOff ? '\n' : ''}${linesOf(entries)}`, { flush: true, mode: 0o600 })
    },
    noted: async () => numberIn(await readFile(number, 'utf8').catch(orNothing)),
    note: async (last) => {
      await mkdir(dirname(number), { recursive: true })
      await writeFile(`${number}.part`, `${last}\n`, { flush: true })
      await rename(`${number}.part`, number)
    },
  }
}
const digits = 15,
  readAtOnce = 20,
  ofOrganisation = '-organisation'
function inBucket(bucket: Bucket, { list, number }: OutsidePlace): Kept {
  const placed = (its: number): string => `${list}${String(its).padStart(digits, '0')}`
  const textAt = async (key: string): Promise<string | undefined> => {
    const bytes = await bucket.read(key)
    return bytes === undefined ? undefined : Buffer.from(bytes).toString('utf8')
  }
  const keysAfter = async (after?: string): Promise<readonly string[]> =>
    (await Array.fromAsync(bucket.list(list, after))).map(({ key }) => key)
  const keysFrom = async (its: number): Promise<readonly string[]> => {
    const keys = await keysAfter(placed(its))
    return keys.length === 0 ? keysAfter() : keys
  }
  const entriesAt = async (keys: readonly string[]): Promise<readonly Entry[]> => {
    const texts: string[] = []
    for (let from = 0; from < keys.length; from += readAtOnce)
      texts.push(
        ...(await Promise.all(keys.slice(from, from + readAtOnce).map(async (key) => (await textAt(key)) ?? ''))),
      )
    return texts.flatMap(entriesOf)
  }
  return {
    entriesFrom: async (its) => entriesAt(await keysFrom(its)),
    entriesOfOrganisations: async () =>
      (await entriesAt((await keysAfter()).filter((key) => key.endsWith(ofOrganisation)))).filter(isOfOrganisation),
    endFrom: async (its) => ({ last: (await entriesAt((await keysFrom(its)).slice(-1))).at(-1), isCutOff: false }),
    append: async (entries) => {
      const last = entries.at(-1)
      if (last !== undefined)
        await bucket.write(
          `${placed(last.number)}-${last.print.slice(0, 16)}${entries.some(isOfOrganisation) ? ofOrganisation : ''}`,
          linesOf(entries),
        )
    },
    noted: async () => numberIn(await textAt(number)),
    note: (last) => bucket.write(number, `${last}\n`),
  }
}
const keptAt = (place: OutsidePlace): Kept =>
  place.bucket === undefined ? onDisk(place) : inBucket(place.bucket, place)
async function add(kept: Kept, taken: readonly Taken[], known: Last): Promise<Last> {
  const { last, isCutOff } = await kept.endFrom(known.number),
    highest = Math.max(last?.number ?? 0, known.number, (await kept.noted()) ?? 0),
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
  await kept.append(entries, isCutOff)
  const end = entries.at(-1) ?? known
  await kept.note(end.number)
  return { number: end.number, print: end.print }
}
async function since(kept: Kept, known: Last): Promise<Since> {
  const all = await kept.entriesFrom(known.number),
    last = all.at(-1),
    noted = await kept.noted(),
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
}
export const outsideListIn = (place: OutsidePlace): OutsideList => {
  const kept = keptAt(place)
  return {
    add: (taken, known) => add(kept, taken, known),
    since: (known) => since(kept, known),
    lastOfEach: async () => [
      ...new Map((await kept.entriesOfOrganisations()).map((e) => [e.organisation, e])).values(),
    ],
  }
}
