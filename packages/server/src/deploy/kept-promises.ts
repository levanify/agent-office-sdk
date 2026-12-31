import { appendFile, mkdir, readFile } from 'node:fs/promises'
import { dirname } from 'node:path'
import { Effect, Schema } from 'effect'
import { ownData } from '@office/core'
import { onceConnected } from '../store/db/connected.ts'
import type { Bucket } from '../store/db/bucket.ts'
import { Announced, lackingIn } from '../contract/announced.ts'
import { ifThere } from '../store/db/if-there.ts'
import { onDisk, type DatabaseTrouble } from '../store/db/trouble.ts'
import { CannotStart } from './cannot-start.ts'
import { ours } from './ours.ts'

const mostNamed = 5
const lacksSaid = (lacks: readonly string[]): string =>
  `This version lacks what was announced to customers already: ${lacks.slice(0, mostNamed).join(', ')}${lacks.length > mostNamed ? ` and ${lacks.length - mostNamed} more` : ''}. Start a version that has it. Nothing in the files was changed`
export type Promises = ReadonlyMap<string, string>
export interface PromisePlace {
  readonly owner: string
  readonly beside: string
  readonly bucket?: Bucket | undefined
}
const readRows = ownData(Schema.Array(Schema.Struct({ name: Schema.String, announced_on: Schema.String }))),
  readAnnounced = Schema.decodeUnknownEffect(Schema.fromJsonString(Announced))
const inLine = (line: string): readonly (readonly [string, string])[] => {
  const [on = '', name = ''] = line.split('\t')
  return name === '' ? [] : [[name, on]]
}

export const ownList = Effect.fn('ownList')(function* () {
  return yield* ours(
    readAnnounced(yield* onDisk(() => readFile(new URL('../contract/announced.json', import.meta.url), 'utf8'))),
  )
})
const inDatabase = (owner: string): Effect.Effect<Promises, DatabaseTrouble> =>
  onceConnected(owner, (client) =>
    Effect.gen(function* () {
      return new Map(
        readRows((yield* client.query('select name, announced_on from announced')).rows).map((r) => [
          r.name,
          r.announced_on,
        ]),
      )
    }),
  )
const textAt = Effect.fn('textAt')(function* ({
  beside,
  bucket,
}: PromisePlace): Effect.fn.Return<string, DatabaseTrouble> {
  return bucket === undefined
    ? ((yield* ifThere(() => readFile(beside, 'utf8'))) ?? '')
    : Buffer.from((yield* bucket.read(beside)) ?? '').toString('utf8')
})
const append = Effect.fn('append')(function* (
  { beside, bucket }: PromisePlace,
  before: string,
  text: string,
): Effect.fn.Return<void, DatabaseTrouble> {
  if (bucket !== undefined) {
    yield* bucket.write(beside, before + text)
    return
  }
  yield* onDisk(() => mkdir(dirname(beside), { recursive: true }))
  yield* onDisk(() => appendFile(beside, text, { flush: true }))
})
export const promisesAt = Effect.fn('promisesAt')(function* (
  place: PromisePlace,
  { announced }: Announced,
): Effect.fn.Return<Promises, DatabaseTrouble> {
  return new Map([
    ...Object.entries(announced),
    ...(yield* textAt(place)).split('\n').flatMap(inLine),
    ...(yield* inDatabase(place.owner)),
  ])
})

export const mustKeep = (promises: Promises, able: readonly string[]): Effect.Effect<void, CannotStart> =>
  Effect.suspend(() => {
    const lacking = lackingIn(promises.keys(), able)
    return lacking.length > 0 ? new CannotStart({ message: lacksSaid(lacking), cause: lacking }) : Effect.void
  })
export const writeDown = Effect.fn('writeDown')(function* (
  place: PromisePlace,
  promises: Promises,
): Effect.fn.Return<void, DatabaseTrouble> {
  if (promises.size === 0) return
  const before = yield* textAt(place),
    known = new Map(before.split('\n').flatMap(inLine)),
    fresh = [...promises].filter(([name]) => !known.has(name))
  if (fresh.length > 0)
    yield* append(
      place,
      before,
      `${before === '' || before.endsWith('\n') ? '' : '\n'}${fresh.map(([name, on]) => `${on}\t${name}`).join('\n')}\n`,
    )
  yield* onceConnected(place.owner, (client) =>
    client.query({
      text: 'insert into announced (name, announced_on) select * from unnest($1::text[], $2::text[]) on conflict do nothing',
      values: [[...promises.keys()], [...promises.values()]],
    }),
  )
})
