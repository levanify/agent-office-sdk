import { Effect, Stream } from 'effect'
import * as buckets from '../store/db/bucket.ts'
import * as lists from '../store/db/outside-list.ts'
import * as scratch from '../store/db/scratch-database.ts'
import * as stored from '../store/db/stored-file.ts'
import * as takenAway from '../store/db/taken-away.ts'
import { migrate as migrating } from '../store/db/migrate.ts'
import { BucketRefused } from '../store/db/trouble.ts'
import { readLicence as reading } from '../access/licence.ts'
import { recordOf as recordAt, type RecordPlace as Place } from '../deploy/record.ts'
import { promised } from './promised.ts'

export interface Bucket {
  readonly name: string
  readonly read: (key: string) => Promise<Uint8Array | undefined>
  readonly write: (key: string, bytes: Uint8Array | string) => Promise<void>
  readonly remove: (key: string) => Promise<void>
  readonly list: (prefix: string, after?: string) => AsyncIterable<buckets.Listed>
}
export interface FileStore {
  readonly put: (organisation: string, name: string, bytes: Uint8Array) => Promise<string>
  readonly putAt: (organisation: string, path: string, bytes: Uint8Array) => Promise<void>
  readonly get: (organisation: string, path: string) => Promise<Uint8Array>
  readonly writtenBefore: (organisation: string, moment: Date) => AsyncIterable<string>
  readonly remove: (organisation: string, path: string) => Promise<void>
  readonly removeAll: (organisation: string) => Promise<void>
}
export interface OutsidePlace extends Omit<lists.OutsidePlace, 'bucket'> {
  readonly bucket?: Bucket
}
export interface RecordPlace extends Omit<Place, 'outside'> {
  readonly outside: OutsidePlace
}
export interface OutsideList {
  readonly add: (taken: readonly lists.Taken[], known: lists.Last) => Promise<lists.Last>
  readonly since: (known: lists.Last) => Promise<lists.Since>
  readonly lastOfEach: () => Promise<readonly lists.Entry[]>
}
export interface ScratchDatabase extends Pick<scratch.ScratchDatabase, 'owner' | 'password'> {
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

export const bucketFrom = (bucket: Bucket): buckets.Bucket => ({
  name: bucket.name,
  read: (key) => answered(() => bucket.read(key)),
  write: (key, bytes) => answered(() => bucket.write(key, bytes)),
  remove: (key) => answered(() => bucket.remove(key)),
  list: (prefix, after) => listed(() => bucket.list(prefix, after)),
})
export const openBucket = (at: buckets.BucketAt): Bucket => {
  const bucket = buckets.openBucket(at)
  return {
    name: bucket.name,
    read: promised(bucket.read),
    write: promised(bucket.write),
    remove: promised(bucket.remove),
    list: (prefix, after) => Stream.toAsyncIterable(bucket.list(prefix, after)),
  }
}
const storeOf = (files: stored.FileStore): FileStore => ({
  put: promised(files.put),
  putAt: promised(files.putAt),
  get: promised(files.get),
  writtenBefore: (organisation, moment) => Stream.toAsyncIterable(files.writtenBefore(organisation, moment)),
  remove: promised(files.remove),
  removeAll: promised(files.removeAll),
})
export const filesOnDisk = (root: string): FileStore => storeOf(stored.filesOnDisk(root))
export const filesInBucket = (bucket: Bucket): FileStore => storeOf(stored.filesInBucket(bucketFrom(bucket)))
export function storageFrom(files: string | FileStore | null | undefined): string | stored.FileStore {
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
export const placeFrom = ({ list, number, bucket }: OutsidePlace): lists.OutsidePlace => ({
  list,
  number,
  ...(bucket === undefined ? {} : { bucket: bucketFrom(bucket) }),
})
export const recordOf = (its: Parameters<typeof recordAt>[0]): RecordPlace => {
  const { outside, ...rest } = recordAt(its)
  return { ...rest, outside: { list: outside.list, number: outside.number } }
}
export const outsideListIn = (place: OutsidePlace): OutsideList => {
  const list = lists.outsideListIn(placeFrom(place))
  return { add: promised(list.add), since: promised(list.since), lastOfEach: promised(list.lastOfEach) }
}
export const catchUp = promised((owner: string, place: OutsidePlace) => takenAway.catchUp(owner, placeFrom(place)))
export const migrate = promised(migrating)
export const readLicence = promised(reading)
export const scratchDatabase = async (
  owner: string,
  password: string,
  report: (error: unknown) => void,
): Promise<ScratchDatabase> => {
  const its = await Effect.runPromise(scratch.scratchDatabase(owner, password, report))
  return { owner: its.owner, password: its.password, ask: promised(its.ask), drop: promised(() => its.drop) }
}
