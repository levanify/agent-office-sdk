import { createHash } from 'node:crypto'
import { appendFile, mkdir, open, readFile, rename, writeFile } from 'node:fs/promises'
import { dirname } from 'node:path'
import { z } from 'zod'

export const Taken = z
  .object({
    what: z.enum(['deleted', 'moved', 'back', 'grant', 'role', 'restricted', 'file_moved', 'file', 'begins', 'gap']),
    organisation: z.string(),
    about: z.string(),
    whose: z.string().nullable(),
    role: z.number().nullable(),
    at: z.string(),
  })
  .readonly()
export type Taken = z.infer<typeof Taken>
export const Last = z.object({ number: z.number(), print: z.string() }).readonly()
export type Last = z.infer<typeof Last>
const Entry = z
  .intersection(
    z.object({ number: z.number(), before: z.string() }),
    z.intersection(Taken, z.object({ print: z.string() })),
  )
  .readonly()
export type Entry = z.infer<typeof Entry>

export type Doubt = 'no list' | 'another list' | 'a gap' | 'no end' | 'end not known'
export interface Since {
  readonly entries: readonly Entry[]
  readonly last: Entry | undefined
  readonly doubts: readonly Doubt[]
}
export interface OutsidePlace {
  readonly list: string
  readonly number: string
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
    return z.unknown().parse(JSON.parse(line))
  } catch (error) {
    if (error instanceof SyntaxError) return undefined
    throw error
  }
}
function entryIn(line: string): readonly Entry[] {
  const read = Entry.safeParse(inLine(line))
  return read.success && printOf(read.data) === read.data.print ? [read.data] : []
}
const entriesIn = async (list: string): Promise<readonly Entry[]> =>
  ((await readFile(list, 'utf8').catch(orNothing)) ?? '')
    .split('\n')
    .flatMap((line) => (line === '' ? [] : entryIn(line)))
const longest = 65_536
async function endOf(list: string): Promise<{ readonly last: Entry | undefined; readonly isCutOff: boolean }> {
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
async function numberIn(file: string): Promise<number | undefined> {
  const text = await readFile(file, 'utf8').catch(orNothing)
  return text !== undefined && /^\d+\n?$/.test(text) ? Number(text) : undefined
}
async function keepNumber(file: string, number: number): Promise<void> {
  await mkdir(dirname(file), { recursive: true })
  await writeFile(`${file}.part`, `${number}\n`, { flush: true })
  await rename(`${file}.part`, file)
}
async function add({ list, number }: OutsidePlace, taken: readonly Taken[], known: Last): Promise<Last> {
  const { last, isCutOff } = await endOf(list),
    highest = Math.max(last?.number ?? 0, known.number, (await numberIn(number)) ?? 0),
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
  await mkdir(dirname(list), { recursive: true })
  await appendFile(list, `${isCutOff ? '\n' : ''}${entries.map((e) => JSON.stringify(e)).join('\n')}\n`, {
    flush: true,
    mode: 0o600,
  })
  const end = entries.at(-1) ?? known
  await keepNumber(number, end.number)
  return { number: end.number, print: end.print }
}
async function since({ list, number }: OutsidePlace, known: Last): Promise<Since> {
  const all = await entriesIn(list),
    last = all.at(-1),
    noted = await numberIn(number),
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
export const outsideListIn = (place: OutsidePlace): OutsideList => ({
  add: (taken, known) => add(place, taken, known),
  since: (known) => since(place, known),
  lastOfEach: async () => [
    ...new Map(
      (await entriesIn(place.list)).flatMap((e) =>
        e.what === 'deleted' || e.what === 'moved' || e.what === 'back' ? [[e.organisation, e]] : [],
      ),
    ).values(),
  ],
})
