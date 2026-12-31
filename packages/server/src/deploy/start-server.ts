import { randomUUID } from 'node:crypto'
import { access, constants, mkdir, readdir, readFile } from 'node:fs/promises'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import type { People, ProjectOptions } from '@agent-access/client'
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
import { after, every } from './lifetime.ts'
import { rustEngineAt, type EngineChoice } from './rust-engine.ts'
import { recordIn, recordOf } from './record.ts'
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
  readonly people: (project: ProjectOptions) => People
  readonly port: number
  readonly host?: string
  readonly appFolder?: string
  readonly licence?: LicenceFile
  readonly report?: (error: unknown) => void
  readonly tell?: (line: string) => void
}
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
export const fileWorkers = (
  fontFolder: URL,
  report: (error: unknown) => void,
  limits: Pick<PoolOptions, 'workers' | 'seconds' | 'secondsToStart' | 'megabytes' | 'sockets' | 'pdfPages'> = {},
  rustEngine?: EngineChoice,
): WorkerPool =>
  new WorkerPool({
    ...limits,
    ...(process.env['OFFICE_ISOLATED_WORKERS'] === undefined
      ? {}
      : { sockets: ['/workers/first/work', '/workers/second/work'] }),
    entry: new URL('./file-worker.ts', import.meta.url),
    gives: {
      fontFolder: fontFolder.href,
      pdfiumFile: pdfiumFile(),
      ...(rustEngine === undefined ? {} : { rustEngine: rustEngine === false ? false : resolve(rustEngine) }),
    },
    report,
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
async function orSay<T>(what: Promise<T>): Promise<T> {
  return what.catch((error: unknown) => {
    if (error instanceof OtherDatabase)
      throw new CannotStart(
        `${error.message}. Start the version that ran with this database before, or restore a backup into an empty one`,
        { cause: error },
      )
    const why = reasons.get(codeOf(error))
    throw why === undefined ? error : new CannotStart(why, { cause: error })
  })
}
const isStarting = (owner: string): Promise<boolean> =>
  withClient(owner, () => Promise.resolve(false)).catch((error: unknown) => {
    if (codeOf(error) === stillStarting) return true
    throw error
  })
async function untilStarted(owner: string, tell: (line: string) => void): Promise<void> {
  for (let left = secondsToWait; left > 0 && (await isStarting(owner)); left--) {
    if (left === secondsToWait)
      tell(`The database is still starting. The server waits for it, for up to ${secondsToWait} seconds`)
    await new Promise<void>((go) => after(1_000, go))
  }
}
async function mayWrite(files: string): Promise<void> {
  await mkdir(files, { recursive: true })
    .then(() => access(files, constants.W_OK))
    .catch((error: unknown) => {
      throw new CannotStart(`The server cannot write in the folder ${files}. Give it to the user who runs the server`, {
        cause: error,
      })
    })
}
async function mayWriteIn(bucket: Bucket): Promise<void> {
  const key = `trial/${randomUUID()}`
  try {
    await bucket.write(key, key)
    const found = (await Array.fromAsync(bucket.list(key))).length === 1 && (await bucket.read(key)) !== undefined
    await bucket.remove(key)
    if (!found) throw new Error('What was written could not be read')
  } catch (error) {
    throw new CannotStart(
      `The server cannot use the bucket ${bucket.name}: ${error instanceof Error ? error.message : String(error)}. Check its name and its address, and that the key may read, write, list and delete in it`,
      { cause: error },
    )
  }
}
async function placeOf(
  files: string | BucketAt,
  record: string | undefined,
): Promise<ReturnType<typeof recordIn> & { readonly store: string | FileStore }> {
  if (typeof files !== 'string') {
    const bucket = openBucket(files)
    await mayWriteIn(bucket)
    return { ...recordIn(bucket), store: filesInBucket(bucket) }
  }
  const place = recordOf({ files, record })
  for (const its of [files, place.folder]) await mayWrite(its)
  return { ...place, store: files }
}
async function licenceIn({ file, publicKey }: LicenceFile): Promise<Licence> {
  const licence = await readLicence(file, publicKey)
  if (isRefusal(licence)) throw new CannotStart(licence.message)
  return licence
}
function orNothing(error: unknown): readonly string[] {
  if (typeof error === 'object' && error !== null && 'code' in error && error.code === 'ENOENT') return []
  throw error
}
async function ourApp(): Promise<string | undefined> {
  const folder = fileURLToPath(new URL('../../app/', import.meta.url))
  return (await readdir(folder).catch(orNothing)).includes('index.html') ? folder : undefined
}
const viewInChat = async (app: string): Promise<string | undefined> =>
  (await readdir(app).catch(orNothing)).includes('in-chat.html')
    ? readFile(join(app, 'in-chat.html'), 'utf8')
    : undefined
export async function startServer({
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
}: StartOptions): Promise<Started> {
  if (typeof pages !== 'boolean') throw new TypeError('pdfPages must be a boolean')
  const origin = new URL(address).origin,
    fontFolder = new URL('../../../draw/fonts/', import.meta.url),
    licence = given === undefined ? undefined : await licenceIn(given),
    app = appFolder ?? (await ourApp()),
    inChat = app === undefined ? undefined : await viewInChat(app)
  const { store, folder, outside, announced: beside } = await placeOf(files, record),
    place: PromisePlace = { owner: options.database.owner, beside, bucket: outside.bucket }
  await orSay(untilStarted(options.database.owner, tell))
  await orSay(migrate(options.database.owner, options.database.password))
  const { again, doubts } = await catchUp(options.database.owner, outside)
  if (again.access + again.files > 0)
    tell(
      `The database was older than the record in ${folder}. Access that was taken away since was taken away again (${again.access} changes), and files that were deleted for good were deleted again (${again.files})`,
    )
  if (doubts.some((doubt) => doubt !== 'end not known'))
    tell(
      `The record in ${folder} is not whole, so a part of it begins anew now. Make a backup today: a restore of an older one cannot know everything that was taken away since`,
    )
  const own = announced ?? (await ownList()),
    promises = await promisesAt(place, own),
    engine = await rustEngineAt(rustEngine),
    pdfium = pages ? await pdfReading(pdfiumFile(), fontFolder) : undefined,
    types = await joinedTypes(fontFolder, (fonts) => (pages ? [pdfPages(fonts, pdfium)] : []), engine),
    office = createServer({
      ...options,
      files: store,
      outside,
      report,
      origin,
      people: people({ origin, resource: `${origin}/mcp`, scopes: ['read', 'write'] }),
      types:
        promises.size === 0
          ? types
          : saying(types, (type, edit) => (pages && type === 'pdf') || promises.has(nameOfEdit(type, edit))),
      workshop: fileWorkers(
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
      morePages: (http) => {
        fontPages(fontFolder)(http)
        if (app !== undefined) appPages(app)(http)
      },
    })
  try {
    mustKeep(promises, office.able())
  } catch (error) {
    await office.close()
    throw error
  }
  await writeDown(place, await promisesAt(place, withoutEarly(own)))
  await orSay(office.listen({ port, ...(host === undefined ? {} : { host }) })).catch(async (error: unknown) => {
    await office.close()
    throw error
  })
  tell(`Large workbooks are calculated by the ${engine === undefined ? 'usual' : 'Rust'} engine`)
  const remind = (): void => {
    const notice = office.licence?.notice(true)
    if (notice !== undefined) tell(notice)
  }
  remind()
  every(86_400_000, remind)
  return { office, address: origin }
}
