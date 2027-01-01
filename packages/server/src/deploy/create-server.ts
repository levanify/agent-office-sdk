import { oneAfterAnother, toTheEnd } from '../store/db/to-the-end.ts'
import { CommitUnknown, NotConnected, reporting, type DatabaseTrouble } from '../store/db/trouble.ts'
import { aside } from '../store/together/going.ts'
import type { Trouble, WorkTrouble } from '../artifacts/trouble.ts'
import type { Page } from '../http/route.ts'
import { Cause, Effect } from 'effect'
import { randomBytes } from 'node:crypto'
import type { AccessFailure, PeopleShape } from '@agent-access/client/effect'
import type { ActionName, Refusal } from '@office/core'
import { LicenceWatch, type Licence } from '../access/licence.ts'
import { limits } from '../access/limits.data.ts'
import { Pace } from '../access/pace.ts'
import { Crowd } from '../access/crowd.ts'
import { isAlone } from '../access/places.ts'
import { Visitors } from '../access/visitors.ts'
import { Settings } from '../access/settings.ts'
import { RightToChange } from '../access/right-to-change.ts'
import { allHandlers } from '../actions/handlers.ts'
import type { Desk } from '../actions/handler.ts'
import { perform, type Reply } from '../actions/perform.ts'
import { Keeper } from '../artifacts/keeper.ts'
import { Looks } from '../artifacts/marks.ts'
import { type Served } from '../artifacts/open-file.ts'
import { registryOf } from '../artifacts/registry.ts'
import { blankFilesHere } from '../artifacts/blank-files.ts'
import { onTheSpot, Workbench, type Painter, type Workshop } from '../artifacts/workbench.ts'
import { namesIn } from '../contract/announced.ts'
import { oldVersions, type OldVersion } from '../contract/old-versions.ts'
import { Contract } from '../contract/published.ts'
import { daysThatCount, Versions } from '../contract/versions.ts'
import { WhoUses } from '../access/who-uses.ts'
import { isKnownOrigin } from '../http/caller.ts'
import { addressesIn, describeAll } from '../http/description.ts'
import type { Doors } from '../http/doors.ts'
import { httpDoor, type HttpDoor } from '../http/http-door.ts'
import { Care } from '../jobs/care.ts'
import { Lane } from '../jobs/lane.ts'
import { Looking, type LookTrouble } from '../plans/looking.ts'
import { beginTrial, type PlanOptions } from '../plans/plans.ts'
import { nowEvery } from '../live/connection.ts'
import { Rooms } from '../live/rooms.ts'
import { mcpPage } from '../mcp/mcp-door.ts'
import { Database } from '../store/db/connection.ts'
import { sharesOf } from '../store/db/fair-line.ts'
import { AccessNews } from '../store/db/access-news.ts'
import { addressesOf } from '../store/db/migrate.ts'
import type { Use } from '../store/together/transaction.ts'
import { outsideListIn, type OutsidePlace } from '../store/db/outside-list.ts'
import { filesOnDisk, type FileStore } from '../store/db/stored-file.ts'
import { after, every } from './lifetime.ts'
import { dateNow, memoryHere } from './memory.ts'
import type { Memory } from '../artifacts/open-files.ts'
import { listenOn, type Listening, type Where } from './listening.ts'

export interface ServerOptions {
  readonly database: {
    readonly owner: string
    readonly password: string
    readonly pooler?: string
    readonly connections?: number
    readonly mostConnections?: number
  }
  readonly files: string | FileStore
  readonly origin: string
  readonly people: PeopleShape
  readonly alsoFrom?: readonly string[]
  readonly addressHeader?: string
  readonly types: readonly Served[]
  readonly report: (error: unknown) => void
  readonly server?: string
  readonly leaseSeconds?: number
  readonly version?: string
  readonly oldVersions?: readonly OldVersion[]
  readonly now?: () => Date
  readonly painter?: Painter
  readonly workshop?: Workshop
  readonly morePages?: readonly Page[]
  readonly inChat?: string
  readonly licence?: Licence
  readonly plans?: PlanOptions
  readonly outside?: OutsidePlace
  readonly memoryForFiles?: Partial<Memory>
  readonly workerMemory?: number
}
export interface Office {
  readonly settings: Settings
  readonly keeper: Keeper
  readonly rooms: Rooms
  readonly care: Care
  readonly plans: {
    readonly look: (organisation: string) => Effect.Effect<void, LookTrouble>
    readonly run: () => Effect.Effect<number, Trouble>
  }
  readonly http: HttpDoor
  readonly able: () => readonly string[]
  readonly licence: LicenceWatch | undefined
  readonly act: (key: string, name: ActionName, input: unknown) => Effect.Effect<Reply | Refusal, WorkTrouble>
  readonly listen: (where: Where) => Effect.Effect<Listening, LookTrouble>
  readonly stillInUse: () => Effect.Effect<readonly Use[], DatabaseTrouble>
  readonly close: Effect.Effect<void>
}
const idle = 10 * 60_000

const addressesFrom =
  (people: PeopleShape) =>
  (organisation: string, ids: readonly string[]): Effect.Effect<readonly string[], AccessFailure> =>
    Effect.map(
      Effect.forEach(ids, (id) => people.identity(id), { concurrency: 'unbounded' }),
      (all) =>
        all.flatMap((its) =>
          its?.person.confirmed === true &&
          (isAlone(organisation) || its.organizations.some(({ id, role }) => id === organisation && role === 'admin'))
            ? [its.person.email]
            : [],
        ),
    )

function sizesOf({ connections, mostConnections: most }: ServerOptions['database']) {
  const {
    transactions,
    transactionsAtTheDoor: door,
    transactionsOfWork: work,
    connectionsOfNews,
    fewestConnections,
  } = limits.atOnce
  if (most === undefined) return { app: connections ?? transactions, door, work }
  if (!Number.isInteger(most) || most < fewestConnections)
    throw new RangeError(`The server needs at least ${fewestConnections} connections to the database`)
  const besideNews = most - connectionsOfNews,
    shareOf = (usual: number): number =>
      Math.min(usual, Math.max(1, Math.floor((besideNews * usual) / (transactions + door + work)))),
    its = { door: shareOf(door), work: shareOf(work) }
  return { ...its, app: besideNews - its.door - its.work }
}

export function createServer(options: ServerOptions): Office {
  const files = typeof options.files === 'string' ? filesOnDisk(options.files) : options.files
  const types = registryOf(
    options.workshop === undefined && options.painter === undefined
      ? options.types.map((type) => ({
          ...type,
          capabilities: Object.freeze({ ...type.capabilities, pages: false, view: false }),
        }))
      : options.types,
  )
  const { report, origin, people, alsoFrom = [], leaseSeconds = 30, now = dateNow } = options,
    outside = options.outside === undefined ? undefined : outsideListIn(options.outside),
    sizes = sizesOf(options.database),
    at = addressesOf(options.database.owner, options.database.password, options.database.pooler),
    crowd = new Crowd(people, () => database, now, report),
    visitors = new Visitors(people, origin, crowd),
    begins = options.plans === undefined ? () => Effect.void : beginTrial(options.plans, now),
    database: Database = new Database(
      at,
      report,
      sharesOf(sizes.app, limits.shareOfTransactions),
      { of: visitors.of, behind: visitors.behind, begins },
      outside,
      sizes,
    )
  const licence = options.licence === undefined ? undefined : new LicenceWatch(options.licence, database, now),
    bench = new Workbench(types, options.painter, report),
    workshop = options.workshop === undefined ? onTheSpot(bench) : blankFilesHere(bench, options.workshop),
    keeper = new Keeper({
      types,
      workshop,
      right: new RightToChange(licence, now),
      files,
      server: options.server ?? randomBytes(8).toString('hex'),
      leaseSeconds,
      now,
      report,
      memory: memoryHere(options.memoryForFiles, options.workerMemory),
    })
  const contract = new Contract(),
    care = new Care(database, keeper),
    pace = new Pace(now),
    rooms: Rooms = new Rooms(keeper, database, pace, () => news.isDeaf()),
    news = new AccessNews(at.news, {
      changed: (organisation) => {
        rooms.accessChanged(organisation)
      },
      fileSaved: (file) => {
        aside(report, rooms.savedElsewhere(file))
      },
      hearsAgain: () => {
        rooms.askAll()
      },
      report,
    }),
    listening = new Set<Listening>()
  keeper.staysWhile((name) => rooms.isOpen(name))
  const quietly = (go: () => Effect.Effect<unknown, unknown>) => (): void => {
      aside(report, Effect.suspend(go))
    },
    accessChanged = (organisation: string): void => {
      rooms.accessChanged(organisation)
    }
  const looking = new Looking({
      database,
      options: options.plans,
      outside,
      origin,
      now,
      addressesOf: addressesFrom(people),
      removeFiles: (organization) => files.removeAll(organization),
      accessChanged,
    }),
    lane = new Lane({ database, kinds: looking.kinds, one: looking.carryOut, report })
  const wake = quietly(() => care.run()),
    wakeLane = quietly(() => lane.run()),
    settings = new Settings({ database, visitors, crowd, accessChanged })
  const desk: Desk = {
    handlers: allHandlers(rooms.selections),
    problems: (name, reply) => contract.check(name, reply),
    database,
    keeper,
    looks: new Looks(),
    origin,
    agentWorkOfAllTrials: options.plans?.agentWorkOfAllTrials ?? null,
    accessChanged,
    folderChanged: accessChanged,
    wake,
    tellWhatAgentsDo: (key, done) => Effect.asVoid(reporting(report)(visitors.tellWhatAgentsDo(key, done))),
    meet: visitors.meet,
    hearWhoIsThere: visitors.hearWhoIsThere,
  }
  const versions = new Versions(options.oldVersions ?? oldVersions, now),
    whoUses = new WhoUses(database, now)
  const doors: Doors = {
    desk,
    people,
    visitors,
    recheck: quietly(() => rooms.checkAll()),
    settings,
    inChat: options.inChat,
    contract,
    versions,
    whoUses,
    types,
    origin,
    alsoFrom,
    now,
    report,
    tickets: rooms.tickets,
    pace,
    addressHeader: options.addressHeader,
    version: options.version ?? '0.5.0',
    mayTryAgain: (error) => error instanceof CommitUnknown || error instanceof NotConnected,
  }
  const http = httpDoor(doors, [mcpPage(doors), ...(options.morePages ?? [])])
  const listenToOthers = quietly(() => news.listen),
    keepTime = quietly(() => licence?.keepTime() ?? Effect.void),
    clean = quietly(() => care.clean())
  const stops = [
    keeper.follow((saved) => {
      rooms.saved(saved)
      wake()
    }),
    every(2_000, wake),
    every(2_000, wakeLane),
    after(60_000, clean),
    every(3_600_000, clean),
    every(10 * 60_000, keepTime),
    every(1_000, () => {
      rooms.tick()
    }),
    every(nowEvery, () => {
      rooms.sayNow()
    }),
    every(
      1_000,
      quietly(() => rooms.tellTyping()),
    ),
    every(1_000, listenToOthers),
    every(
      (leaseSeconds * 1_000) / 3,
      quietly(() => rooms.checkAll()),
    ),
    every(60_000, () => {
      keeper.tidy(dateNow().getTime() - idle)
    }),
  ]
  keepTime()
  listenToOthers()
  let closing: Effect.Effect<void> | undefined
  const close = Effect.gen(function* () {
    for (const stop of stops) stop()
    rooms.close()
    yield* Effect.forEach(listening, (its) => its.close, { concurrency: 'unbounded', discard: true })
    yield* reporting(report)(toTheEnd([care.run(), lane.run()]))
    yield* keeper.close
    yield* reporting(report)(database.letGo(keeper.world.server))
    yield* Effect.catchCause(
      oneAfterAnother([workshop.close(), news.close, database.close(), people.recorded]),
      (cause) => Effect.die(Cause.squash(cause)),
    )
  })
  return {
    settings,
    keeper,
    rooms,
    care,
    plans: {
      look: (organisation) =>
        Effect.gen(function* () {
          yield* looking.ask(organisation)
          wakeLane()
        }),
      run: () => lane.run(),
    },
    http,
    licence,
    act: (key, name, input) => perform(desk, { key }, name, input),
    listen: (where) =>
      Effect.gen(function* () {
        if (licence !== undefined) yield* licence.keepTime()
        yield* looking.closeAgain()
        const its = listenOn(http, rooms, (from) => isKnownOrigin(doors, from), {
          addressHeader: options.addressHeader,
          ...where,
        })
        listening.add(its)
        return its
      }),
    stillInUse: () => database.whoUses(daysThatCount),
    able: () =>
      namesIn(
        describeAll(contract, '', types, versions.all, () => true),
        { addresses: addressesIn(http), records: new Map([...types].map(([name, its]) => [name, its.records])) },
      ),
    close: Effect.flatMap(Effect.cached(Effect.uninterruptible(close)), (once) => (closing ??= once)),
  }
}
