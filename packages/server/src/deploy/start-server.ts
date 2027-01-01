import { Cause, Effect, Stream } from 'effect'
import { randomUUID } from 'node:crypto'
import { access, constants, mkdir, readdir, readFile } from 'node:fs/promises'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import type { ProjectOptions } from '@agent-access/client'
import type { PeopleShape } from '@agent-access/client/effect'
import { isRefusal } from '@office/core'
import { readLicence, type Licence } from '../access/licence.ts'
import { openBucket, type Bucket, type BucketAt } from '../store/db/bucket.ts'
import { withClient } from '../store/db/connected.ts'
import { migrate, OtherDatabase } from '../store/db/migrate.ts'
import { appPages, fontPages } from './app-pages.ts'
import { saying } from '../artifacts/open-file.ts'
import { nameOfEdit, withoutEarly, type Announced } from '../contract/announced.ts'
import { CannotStart } from './cannot-start.ts'
import { createServer, type Office, type ServerOptions } from './create-server.ts'
import { pdfPages } from './pdf-pages.ts'
import { pdfiumFile, pdfReading } from './pdf-reading.ts'
import { joinedTypes } from './joined-types.ts'
import { mustKeep, ownList, promisesAt, writeDown, type PromisePlace } from './kept-promises.ts'
import { every } from './timers.ts'
import { rustEngineAt, type EngineChoice } from './rust-engine.ts'
import { recordIn, recordOf, type RecordPlace } from './record.ts'
import { ifThere } from '../store/db/if-there.ts'
import { asItCame, BucketRefused, onDisk, type DatabaseTrouble } from '../store/db/trouble.ts'
import type { LookTrouble } from '../plans/looking.ts'
import { isolatedSockets } from './surroundings.ts'
import { filesInBucket, type FileStore } from '../store/db/stored-file.ts'
import { catchUp } from '../store/db/taken-away.ts'
import { WorkerPool, type PoolOptions } from './worker-pool.ts'

export interface LicenceFile {
  readonly file: string
  readonly publicKey: string
}
export interface StartOptions extends Pick<
  ServerOptions,
  'database' | 'alsoFrom' | 'addressHeader' | 'server' | 'plans' | 'workerMemory'
> {
  readonly files: string | BucketAt
  readonly record?: string
  readonly announced?: Announced
  readonly pdfPages?: boolean
  readonly rustEngine?: EngineChoice
  readonly address: string
  readonly people: (project: ProjectOptions) => Effect.Effect<PeopleShape, CannotStart>
  readonly port: number
  readonly host?: string
  readonly appFolder?: string
  readonly licence?: LicenceFile
  readonly report?: (error: unknown) => void
  readonly tell?: (line: string) => void
}
export type StartTrouble = CannotStart | LookTrouble | OtherDatabase
export interface Started {
  readonly office: Office
  readonly address: string
}

export const lineFor = (error: unknown): string =>
  error instanceof Error
    ? `${error.stack ?? error.message}${error.cause === undefined ? '' : `\nCaused by: ${lineFor(error.cause)}`}`
    : String(error)
const toTheLog = (error: unknown): void => {
  process.stderr.write(`${lineFor(error)}\n`)
}
export const fileWorkers = Effect.fn('fileWorkers')(function* (
  fontFolder: URL,
  report: (error: unknown) => void,
  limits: Pick<PoolOptions, 'workers' | 'seconds' | 'secondsToStart' | 'megabytes' | 'sockets' | 'pdfPages'> = {},
  rustEngine?: EngineChoice,
) {
  const sockets = yield* isolatedSockets
  return new WorkerPool({
    ...limits,
    ...(sockets === undefined ? {} : { sockets }),
    entry: new URL('./file-worker.ts', import.meta.url),
    gives: {
      fontFolder: fontFolder.href,
      pdfiumFile: pdfiumFile(),
      ...(rustEngine === undefined ? {} : { rustEngine: rustEngine === false ? false : resolve(rustEngine) }),
    },
    report,
  })
})

const stillStarting = '57P03'
const secondsToWait = 30
const reasons: ReadonlyMap<string, string> = new Map([
  ['ECONNREFUSED', 'The database does not answer. Check its address, and that it is running'],
  ['ERR_POSTGRES_CONNECTION_REFUSED', 'The database does not answer. Check its address, and that it is running'],
  [stillStarting, 'The database is still starting. Start the server again when the database is ready'],
  ['ENOTFOUND', 'There is no computer with the name in the address of the database'],
  ['ETIMEDOUT', 'The database does not answer. Check its address, and the firewall in between'],
  ['28P01', 'The database does not accept this password'],
  ['28000', 'The database does not let this user in'],
  ['3D000', 'This database does not exist yet. Make it first, and give it to the user in the address'],
  [
    '42501',
    'The user of the database has too few rights. It has to own the database and needs the right CREATEROLE. If another user made office_gate and office_rows on this database server, start with that user, or let it give both to this one with admin option',
  ],
  ['EADDRINUSE', 'Another program uses this port already. Choose another one, or stop that program'],
])
const codeOf = (error: unknown): string =>
  typeof error === 'object' && error !== null && 'code' in error
    ? String(error.code)
    : error instanceof Error && error.cause !== undefined
      ? codeOf(error.cause)
      : ''
const orSay = <T, E>(what: Effect.Effect<T, E>): Effect.Effect<T, E | CannotStart> =>
  Effect.matchCauseEffect(asItCame(what), {
    onSuccess: (done): Effect.Effect<T, E | CannotStart> => Effect.succeed(done),
    onFailure: (cause): Effect.Effect<T, E | CannotStart> => {
      const error = Cause.squash(cause)
      if (error instanceof OtherDatabase)
        return new CannotStart({
          message: `${error.message}. Start the version that ran with this database before, or restore a backup into an empty one`,
          cause: error,
        })
      const why = reasons.get(codeOf(error))
      return why === undefined ? Effect.failCause(cause) : new CannotStart({ message: why, cause: error })
    },
  })
const isStarting = (owner: string): Effect.Effect<boolean, DatabaseTrouble> =>
  withClient(owner, () => Effect.succeed(false)).pipe(
    Effect.catchIf(
      (error) => codeOf(error) === stillStarting,
      () => Effect.succeed(true),
    ),
  )
const untilStarted = Effect.fn('untilStarted')(function* (
  owner: string,
  tell: (line: string) => void,
): Effect.fn.Return<void, DatabaseTrouble> {
  for (let left = secondsToWait; left > 0 && (yield* isStarting(owner)); left--) {
    if (left === secondsToWait)
      tell(`The database is still starting. The server waits for it, for up to ${secondsToWait} seconds`)
    yield* Effect.sleep(1_000)
  }
})
const mayWrite = (files: string): Effect.Effect<void, CannotStart> =>
  onDisk(() => mkdir(files, { recursive: true }).then(() => access(files, constants.W_OK))).pipe(
    Effect.mapError(
      ({ cause }) =>
        new CannotStart({
          message: `The server cannot write in the folder ${files}. Give it to the user who runs the server`,
          cause,
        }),
    ),
  )
const mayWriteIn = (bucket: Bucket): Effect.Effect<void, CannotStart> =>
  Effect.gen(function* () {
    const key = `trial/${randomUUID()}`
    yield* bucket.write(key, key)
    const listed = yield* Stream.runCollect(bucket.list(key)),
      found = listed.length === 1 && (yield* bucket.read(key)) !== undefined
    yield* bucket.remove(key)
    if (!found) return yield* new BucketRefused({ message: 'What was written could not be read', status: 200 })
  }).pipe(
    Effect.mapError(
      (cause) =>
        new CannotStart({
          message: `The server cannot use the bucket ${bucket.name}: ${cause.message}. Check its name and its address, and that the key may read, write, list and delete in it`,
          cause,
        }),
    ),
  )
interface PlaceOfFiles extends Omit<RecordPlace, 'generationFile'> {
  readonly store: string | FileStore
}
const placeOf = Effect.fn('placeOf')(function* (
  files: string | BucketAt,
  record: string | undefined,
): Effect.fn.Return<PlaceOfFiles, CannotStart> {
  if (typeof files !== 'string') {
    const bucket = openBucket(files)
    yield* mayWriteIn(bucket)
    return { ...recordIn(bucket), store: filesInBucket(bucket) }
  }
  const place = recordOf({ files, record })
  for (const its of [files, place.folder]) yield* mayWrite(its)
  return { ...place, store: files }
})
const licenceIn = Effect.fn('licenceIn')(function* ({
  file,
  publicKey,
}: LicenceFile): Effect.fn.Return<Licence, CannotStart | DatabaseTrouble> {
  const licence = yield* readLicence(file, publicKey)
  if (isRefusal(licence)) return yield* new CannotStart({ message: licence.message })
  return licence
})
const has = (folder: string, name: string): Effect.Effect<boolean> =>
  Effect.map(
    ifThere(() => readdir(folder)),
    (names) => names?.includes(name) === true,
  )
const ourApp = Effect.gen(function* () {
  const folder = fileURLToPath(new URL('../../app/', import.meta.url))
  return (yield* has(folder, 'index.html')) ? folder : undefined
})
const viewInChat = Effect.fn('viewInChat')(function* (app: string) {
  return (yield* has(app, 'in-chat.html'))
    ? yield* onDisk(() => readFile(join(app, 'in-chat.html'), 'utf8'))
    : undefined
})
export const startServer = Effect.fn('startServer')(function* ({
  address,
  people,
  port,
  host,
  appFolder,
  files,
  record,
  announced,
  pdfPages: pages = false,
  rustEngine,
  licence: given,
  report = toTheLog,
  tell = toTheLog,
  ...options
}: StartOptions): Effect.fn.Return<Started, StartTrouble> {
  if (typeof pages !== 'boolean') return yield* Effect.die(new TypeError('pdfPages must be a boolean'))
  const origin = new URL(address).origin,
    fontFolder = new URL('../../../draw/fonts/', import.meta.url),
    licence = given === undefined ? undefined : yield* licenceIn(given),
    app = appFolder ?? (yield* ourApp),
    inChat = app === undefined ? undefined : yield* viewInChat(app)
  const { store, folder, outside, announced: beside } = yield* placeOf(files, record),
    place: PromisePlace = { owner: options.database.owner, beside, bucket: outside.bucket }
  yield* orSay(untilStarted(options.database.owner, tell))
  yield* orSay(migrate(options.database.owner, options.database.password))
  const { again, doubts } = yield* catchUp(options.database.owner, outside)
  if (again.access + again.files > 0)
    tell(
      `The database was older than the record in ${folder}. Access that was taken away since was taken away again (${again.access} changes), and files that were deleted for good were deleted again (${again.files})`,
    )
  if (doubts.some((doubt) => doubt !== 'end not known'))
    tell(
      `The record in ${folder} is not whole, so a part of it begins anew now. Make a backup today: a restore of an older one cannot know everything that was taken away since`,
    )
  const own = announced ?? (yield* ownList()),
    promises = yield* promisesAt(place, own),
    engine = yield* rustEngineAt(rustEngine),
    pdfium = pages ? yield* pdfReading(pdfiumFile(), fontFolder) : undefined,
    types = yield* joinedTypes(fontFolder, (fonts) => (pages ? [pdfPages(fonts, pdfium)] : []), engine),
    office = createServer({
      ...options,
      files: store,
      outside,
      report,
      origin,
      people: yield* people({ origin, resource: `${origin}/mcp`, scopes: ['read', 'write'] }),
      types:
        promises.size === 0
          ? types
          : saying(types, (type, edit) => (pages && type === 'pdf') || promises.has(nameOfEdit(type, edit))),
      workshop: yield* fileWorkers(
        fontFolder,
        report,
        {
          pdfPages: pages,
          ...(options.workerMemory === undefined ? {} : { megabytes: options.workerMemory }),
        },
        rustEngine,
      ),
      ...(licence === undefined ? {} : { licence }),
      ...(inChat === undefined ? {} : { inChat }),
      morePages: [...fontPages(fontFolder), ...(app === undefined ? [] : appPages(app))],
    })
  yield* Effect.gen(function* () {
    yield* mustKeep(promises, office.able())
    yield* writeDown(place, yield* promisesAt(place, withoutEarly(own)))
    yield* orSay(office.listen({ port, ...(host === undefined ? {} : { host }) }))
  }).pipe(Effect.onError(() => office.close))
  tell(`Large workbooks are calculated by the ${engine === undefined ? 'usual' : 'Rust'} engine`)
  const remind = (): void => {
    const notice = office.licence?.notice(true)
    if (notice !== undefined) tell(notice)
  }
  remind()
  every(report, 86_400_000, remind)
  return { office, address: origin }
})
