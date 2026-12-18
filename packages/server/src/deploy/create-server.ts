import { randomBytes } from 'node:crypto'
import type { ActionName, Refusal } from '@office/core'
import type { Hono } from 'hono'
import { ConnectedApps } from '../access/connected-apps.ts'
import { LicenceWatch, type Licence } from '../access/licence.ts'
import { OpenId, type Provider } from '../access/openid.ts'
import { limits } from '../access/limits.data.ts'
import { Pace } from '../access/pace.ts'
import { OwnApplications } from '../access/own-application.ts'
import { Settings } from '../access/settings.ts'
import { SignIn } from '../access/sign-in.ts'
import { allHandlers } from '../actions/handlers.ts'
import type { Desk } from '../actions/handler.ts'
import { perform, type Reply } from '../actions/perform.ts'
import { Keeper } from '../artifacts/keeper.ts'
import { Looks } from '../artifacts/marks.ts'
import { registryOf, type Served } from '../artifacts/open-file.ts'
import { onTheSpot, Workbench, type Painter, type Workshop } from '../artifacts/workbench.ts'
import { oldVersions, type OldVersion } from '../contract/old-versions.ts'
import { Contract } from '../contract/published.ts'
import { Versions } from '../contract/versions.ts'
import { WhoUses } from '../contract/who-uses.ts'
import { isKnownOrigin } from '../http/caller.ts'
import type { Doors } from '../http/doors.ts'
import { httpDoor } from '../http/http-door.ts'
import { Care } from '../jobs/care.ts'
import { Rooms } from '../live/rooms.ts'
import { mcpRoutes } from '../mcp/mcp-door.ts'
import { CommitUnknown, Database } from '../store/db/connection.ts'
import { sharesOf } from '../store/db/fair-line.ts'
import { addressesOf } from '../store/db/migrate.ts'
import type { Use } from '../store/version-use.ts'
import { filesOnDisk } from '../store/db/stored-file.ts'
import { after, every } from './lifetime.ts'
import { listenOn, type Listening, type Where } from './listening.ts'

export interface ServerOptions {
  readonly database: { readonly owner: string; readonly password: string; readonly connections?: number }
  readonly files: string
  readonly origin: string
  readonly alsoFrom?: readonly string[]
  readonly addressHeader?: string
  readonly internalHosts?: readonly string[]
  readonly types: readonly Served[]
  readonly report: (error: unknown) => void
  readonly server?: string
  readonly leaseSeconds?: number
  readonly version?: string
  readonly oldVersions?: readonly OldVersion[]
  readonly now?: () => Date
  readonly painter?: Painter
  readonly workshop?: Workshop
  readonly signInWith?: readonly Provider[]
  readonly morePages?: (app: Hono) => void
  readonly licence?: Licence
}
export interface Office {
  readonly signIn: SignIn
  readonly settings: Settings
  readonly keeper: Keeper
  readonly rooms: Rooms
  readonly care: Care
  readonly http: Hono
  readonly licence: LicenceWatch | undefined
  readonly act: (key: string, name: ActionName, input: unknown) => Promise<Reply | Refusal>
  readonly listen: (where: Where) => Promise<Listening>
  readonly stillInUse: () => Promise<readonly Use[]>
  readonly close: () => Promise<void>
}
const idle = 10 * 60_000

export function createServer(options: ServerOptions): Office {
  const { report, origin, alsoFrom = [], leaseSeconds = 30, now = () => new Date() } = options, database = new Database(addressesOf(options.database.owner, options.database.password), report, sharesOf(options.database.connections ?? limits.atOnce.transactions, limits.shareOfTransactions))
  const types = registryOf(options.types), licence = options.licence === undefined ? undefined : new LicenceWatch(options.licence, database, now), workshop = options.workshop ?? onTheSpot(new Workbench(types, options.painter, report)), keeper = new Keeper({ types, workshop, licence, files: filesOnDisk(options.files), server: options.server ?? randomBytes(8).toString('hex'), leaseSeconds, now, report })
  const contract = new Contract(), care = new Care(database, keeper), signIn = new SignIn(database), pace = new Pace(now), rooms = new Rooms(keeper, database, pace), listening = new Set<Listening>()
  const quietly = (go: () => Promise<unknown>) => (): void => { go().catch(report) }, wake = quietly(() => care.run())
  const accessChanged = (organisation: string): void => { rooms.accessChanged(organisation) }, settings = new Settings(database, accessChanged)
  const desk: Desk = { handlers: allHandlers(), problems: (name, reply) => contract.check(name, reply), database, keeper, looks: new Looks(), origin, accessChanged, folderChanged: accessChanged, wake }
  const versions = new Versions(options.oldVersions ?? oldVersions, now), whoUses = new WhoUses(database, versions, now)
  const doors: Doors = {
    desk, signIn, settings, contract, versions, whoUses, types, origin, alsoFrom, now, report, apps: new ConnectedApps(database, options.internalHosts ?? [], now), ownApplications: new OwnApplications(database, origin, now), openIds: (options.signInWith ?? []).map((p) => new OpenId(p, `${origin}/sign-in/back/${p.name}`, now, database)), tickets: rooms.tickets, pace, addressHeader: options.addressHeader, version: options.version ?? '0.1.0',
    mayTryAgain: (error) => error instanceof CommitUnknown,
  }
  const http = httpDoor(doors, (app) => { mcpRoutes(doors)(app); options.morePages?.(app) })
  const keepTime = quietly(async () => licence?.keepTime()), clean = quietly(() => care.clean())
  const stops = [
    keeper.follow((saved) => { rooms.saved(saved); wake() }), every(2_000, wake), after(60_000, clean), every(3_600_000, clean), every(10 * 60_000, keepTime), every(1_000, () => { rooms.tick() }), every((leaseSeconds * 1_000) / 3, quietly(() => rooms.checkAll())),
    every(60_000, () => { keeper.tidy(Date.now() - idle, (name) => rooms.isOpen(name)) }),
  ]
  keepTime()
  const close = async (): Promise<void> => {
    for (const stop of stops) stop()
    rooms.close()
    await Promise.all([...listening].map((its) => its.close()))
    await care.run().catch((error: unknown) => { report(error); return 0 })
    await keeper.close()
    await database.letGo(keeper.world.server).catch(report)
    await workshop.close()
    await database.close()
  }
  let closing: Promise<void> | undefined
  return {
    signIn, settings, keeper, rooms, care, http, licence, act: (key, name, input) => perform(desk, { key }, name, input),
    listen: async (where) => { await licence?.keepTime(); const its = await listenOn(http, rooms, (from) => isKnownOrigin(doors, from), { addressHeader: options.addressHeader, ...where }); listening.add(its); return its },
    stillInUse: () => whoUses.stillInUse(),
    close: () => (closing ??= close()),
  }
}
