import { Effect, Stream } from 'effect'
import { type Bucket as BucketInside, type BucketAt, type Listed, openBucket as bucketAt } from '../store/db/bucket.ts'
import {
  type Entry,
  type Last,
  type OutsidePlace as PlaceInside,
  type Since,
  type Taken,
  outsideListIn as listIn,
} from '../store/db/outside-list.ts'
import { type ScratchDatabase as ScratchInside, scratchDatabase as scratchAt } from '../store/db/scratch-database.ts'
import {
  type FileStore as StoreInside,
  filesInBucket as storeInBucket,
  filesOnDisk as storeOnDisk,
} from '../store/db/stored-file.ts'
import { catchUp as catchingUp } from '../store/db/taken-away.ts'
import { migrate as migrating } from '../store/db/migrate.ts'
import { asItCame, BucketRefused } from '../store/db/trouble.ts'
import { readLicence as reading } from '../access/licence.ts'
import { recordOf as recordAt, type RecordPlace as Place } from '../deploy/record.ts'
import { promised } from './promised.ts'

export interface Bucket {
  readonly name: string
  readonly read: (key: string) => Promise<Uint8Array | undefined>
  readonly write: (key: string, bytes: Uint8Array | string) => Promise<void>
  readonly remove: (key: string) => Promise<void>
  readonly list: (prefix: string, after?: string) => AsyncIterable<Listed>
}
export interface FileStore {
  readonly put: (organisation: string, name: string, bytes: Uint8Array) => Promise<string>
  readonly putAt: (organisation: string, path: string, bytes: Uint8Array) => Promise<void>
  readonly get: (organisation: string, path: string) => Promise<Uint8Array>
  readonly writtenBefore: (organisation: string, moment: Date) => AsyncIterable<string>
  readonly remove: (organisation: string, path: string) => Promise<void>
  readonly removeAll: (organisation: string) => Promise<void>
}
export interface OutsidePlace extends Omit<PlaceInside, 'bucket'> {
  readonly bucket?: Bucket
}
export interface RecordPlace extends Omit<Place, 'outside'> {
  readonly outside: OutsidePlace
}
export interface OutsideList {
  readonly add: (taken: readonly Taken[], known: Last) => Promise<Last>
  readonly since: (known: Last) => Promise<Since>
  readonly lastOfEach: () => Promise<readonly Entry[]>
}
export interface ScratchDatabase extends Pick<ScratchInside, 'owner' | 'password'> {
  readonly ask: (text: string, values?: readonly unknown[]) => Promise<readonly Readonly<Record<string, unknown>>[]>
  readonly drop: () => Promise<void>
}

const orBroken = (error: unknown): Effect.Effect<never, BucketRefused> =>
  error instanceof BucketRefused ? Effect.fail(error) : Effect.die(error)
const answered = <T>(ask: () => Promise<T>): Effect.Effect<T, BucketRefused> =>
  Effect.catch(Effect.tryPromise({ try: ask, catch: (error) => error }), orBroken)
const listed = <T>(ask: () => AsyncIterable<T>): Stream.Stream<T, BucketRefused> =>
  Stream.catch(
    Stream.suspend(() => Stream.fromAsyncIterable(ask(), (error) => error)),
    (error) => Stream.fromEffect(orBroken(error)),
  )

export const bucketFrom = (bucket: Bucket): BucketInside => ({
  name: bucket.name,
  read: (key) => answered(() => bucket.read(key)),
  write: (key, bytes) => answered(() => bucket.write(key, bytes)),
  remove: (key) => answered(() => bucket.remove(key)),
  list: (prefix, after) => listed(() => bucket.list(prefix, after)),
})
export const openBucket = (at: BucketAt): Bucket => {
  const bucket = bucketAt(at)
  return {
    name: bucket.name,
    read: promised(bucket.read),
    write: promised(bucket.write),
    remove: promised(bucket.remove),
    list: (prefix, after) => Stream.toAsyncIterable(bucket.list(prefix, after)),
  }
}
const storeOf = (files: StoreInside): FileStore => ({
  put: promised(files.put),
  putAt: promised(files.putAt),
  get: promised(files.get),
  writtenBefore: (organisation, moment) =>
    Stream.toAsyncIterable(
      Stream.catchTag(files.writtenBefore(organisation, moment), 'DiskRefused', ({ cause }) => Stream.die(cause)),
    ),
  remove: promised(files.remove),
  removeAll: promised(files.removeAll),
})
export const filesOnDisk = (root: string): FileStore => storeOf(storeOnDisk(root))
export const filesInBucket = (bucket: Bucket): FileStore => storeOf(storeInBucket(bucketFrom(bucket)))
export function storageFrom(files: string | FileStore | null | undefined): string | StoreInside {
  if (typeof files === 'string') return files
  if (
    typeof files !== 'object' ||
    files === null ||
    typeof files.put !== 'function' ||
    typeof files.putAt !== 'function' ||
    typeof files.get !== 'function' ||
    typeof files.writtenBefore !== 'function' ||
    typeof files.remove !== 'function' ||
    typeof files.removeAll !== 'function'
  )
    throw new TypeError('Provide a folder path or a complete FileStore')
  return {
    put: (organisation, name, bytes) => answered(() => files.put(organisation, name, bytes)),
    putAt: (organisation, path, bytes) => answered(() => files.putAt(organisation, path, bytes)),
    get: (organisation, path) => answered(() => files.get(organisation, path)),
    writtenBefore: (organisation, moment) => listed(() => files.writtenBefore(organisation, moment)),
    remove: (organisation, path) => answered(() => files.remove(organisation, path)),
    removeAll: (organisation) => answered(() => files.removeAll(organisation)),
  }
}
export const placeFrom = ({ list, number, bucket }: OutsidePlace): PlaceInside => ({
  list,
  number,
  ...(bucket === undefined ? {} : { bucket: bucketFrom(bucket) }),
})
export const recordOf = (its: Parameters<typeof recordAt>[0]): RecordPlace => {
  const { outside, ...rest } = recordAt(its)
  return { ...rest, outside: { list: outside.list, number: outside.number } }
}
export const outsideListIn = (place: OutsidePlace): OutsideList => {
  const list = listIn(placeFrom(place))
  return { add: promised(list.add), since: promised(list.since), lastOfEach: promised(list.lastOfEach) }
}
export const catchUp = promised((owner: string, place: OutsidePlace) => catchingUp(owner, placeFrom(place)))
export const migrate = promised(migrating)
export const readLicence = promised(reading)
export const scratchDatabase = async (
  owner: string,
  password: string,
  report: (error: unknown) => void,
): Promise<ScratchDatabase> => {
  const its = await Effect.runPromise(asItCame(scratchAt(owner, password, report)))
  return { owner: its.owner, password: its.password, ask: promised(its.ask), drop: promised(() => its.drop) }
}
