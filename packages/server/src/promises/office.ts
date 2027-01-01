import { Context, Effect, Layer } from 'effect'
import type { People } from '@agent-access/client'
import { layerFrom, People as Peoples, type PeopleShape } from '@agent-access/client/effect'
import type { ActionName, Refusal } from '@office/core'
import type { LicenceWatch } from '../access/licence.ts'
import type { Settings as Inside } from '../access/settings.ts'
import type { Reply } from '../actions/perform.ts'
import type { Memory } from '../artifacts/open-files.ts'
import * as creating from '../deploy/create-server.ts'
import type { Listening as ListeningInside, Where } from '../deploy/listening.ts'
import type { Listed } from '../http/http-door.ts'
import type { Page as Inner } from '../http/route.ts'
import type { Connection, Line } from '../live/connection.ts'
import type { Use } from '../store/together/transaction.ts'
import { answerOf, atOnce, promised } from '../store/db/running.ts'
import { placeFrom, storageFrom, type FileStore, type OutsidePlace } from './storage.ts'
import { painterFrom, workshopFrom, type Painter, type Workshop } from './workshops.ts'

export interface Page {
  readonly method: Inner['method']
  readonly path: Inner['path']
  readonly answer: (request: Request, peerAddress: string | undefined) => Response | Promise<Response>
}
interface MemoryOptions extends Omit<Memory, 'pause' | 'others'> {
  readonly pause: () => Promise<void>
  readonly others: () => Promise<void>
}
export interface ServerOptions extends Omit<
  creating.ServerOptions,
  'files' | 'people' | 'painter' | 'workshop' | 'morePages' | 'outside' | 'memoryForFiles'
> {
  readonly files: string | FileStore
  readonly people: People
  readonly painter?: Painter
  readonly workshop?: Workshop
  readonly morePages?: readonly Page[]
  readonly outside?: OutsidePlace
  readonly memoryForFiles?: Partial<MemoryOptions>
}
type Asking<F> = F extends (...given: infer Given) => Effect.Effect<infer T, unknown>
  ? (...given: Given) => Promise<T>
  : never
type SettingsOf = Pick<
  Inside,
  | 'me'
  | 'deleteOrganisation'
  | 'planAndUse'
  | 'movesFrom'
  | 'askToMove'
  | 'cancelMove'
  | 'addWorkspace'
  | 'people'
  | 'approval'
  | 'access'
  | 'shared'
  | 'ownerless'
  | 'giveOwner'
  | 'closed'
  | 'bringBack'
>
export type Settings = { readonly [K in keyof SettingsOf]: Asking<SettingsOf[K]> }
export interface Listening {
  readonly port: number
  readonly pendingRequests: number
  readonly pendingWebSockets: number
  readonly close: () => Promise<void>
}
export interface LiveLine extends Pick<Connection, 'said' | 'end'> {
  readonly settled: () => Promise<void>
}
export interface Office {
  readonly settings: Settings
  readonly keeper: Pick<creating.Office['keeper'], 'openFiles' | 'tidy'>
  readonly rooms: {
    readonly tickets: { readonly keep: (key: string) => Promise<string> }
    readonly connections: number
    readonly isDeaf: () => boolean
    readonly connect: (line: Line, from?: string) => LiveLine
    readonly tick: () => void
    readonly checkAll: () => Promise<void>
  }
  readonly care: { readonly run: () => Promise<number>; readonly clean: () => Promise<number> }
  readonly plans: { readonly look: (organisation: string) => Promise<void>; readonly run: () => Promise<number> }
  readonly http: {
    readonly routes: readonly Listed[]
    readonly fetch: (request: Request, from?: { readonly peerAddress?: string }) => Promise<Response>
    readonly request: (path: string, init?: RequestInit) => Promise<Response>
  }
  readonly able: () => readonly string[]
  readonly licence:
    | (Pick<LicenceWatch, 'licence' | 'standing' | 'refusal' | 'notice'> & { readonly keepTime: () => Promise<void> })
    | undefined
  readonly act: (key: string, name: ActionName, input: unknown) => Promise<Reply | Refusal>
  readonly listen: (where: Where) => Promise<Listening>
  readonly stillInUse: () => Promise<readonly Use[]>
  readonly close: () => Promise<void>
  readonly effect: creating.Office
}

export const peopleFrom = (people: People): Effect.Effect<PeopleShape> =>
  Effect.scoped(Effect.map(Layer.build(layerFrom(people)), Context.get(Peoples)))
const pageFrom = ({ method, path, answer }: Page): Inner => ({
  method,
  path,
  answer: ({ request, peer }) => answerOf(() => Promise.try(answer, request, peer)),
})
const memoryFrom = ({ pause, others, ...its }: Partial<MemoryOptions>): Partial<Memory> => ({
  ...its,
  ...(pause === undefined ? {} : { pause: () => answerOf(pause) }),
  ...(others === undefined ? {} : { others: () => answerOf(others) }),
})
const settingsOf = (its: Inside): Settings => ({
  me: promised((key) => its.me(key)),
  deleteOrganisation: promised((...given) => its.deleteOrganisation(...given)),
  planAndUse: promised((key) => its.planAndUse(key)),
  movesFrom: promised((key) => its.movesFrom(key)),
  askToMove: promised((...given) => its.askToMove(...given)),
  cancelMove: promised((key) => its.cancelMove(key)),
  addWorkspace: promised((...given) => its.addWorkspace(...given)),
  people: promised((key) => its.people(key)),
  approval: promised((...given) => its.approval(...given)),
  access: promised((...given) => its.access(...given)),
  shared: promised((...given) => its.shared(...given)),
  ownerless: promised((key) => its.ownerless(key)),
  giveOwner: promised((...given) => its.giveOwner(...given)),
  closed: promised((...given) => its.closed(...given)),
  bringBack: promised((...given) => its.bringBack(...given)),
})
const licenceOf = (its: LicenceWatch): NonNullable<Office['licence']> => ({
  licence: its.licence,
  standing: () => its.standing(),
  refusal: () => its.refusal(),
  notice: (isAdministrator) => its.notice(isAdministrator),
  keepTime: promised(its.keepTime),
})
const listeningOf = (listening: ListeningInside): Listening => ({
  port: listening.port,
  get pendingRequests() {
    return listening.pendingRequests
  },
  get pendingWebSockets() {
    return listening.pendingWebSockets
  },
  close: promised(() => listening.close),
})
export const officeOf = (its: creating.Office): Office => {
  const { rooms, keeper, care, plans, http, licence } = its
  const fetch: Office['http']['fetch'] = (request, from) => http.fetch(request, from?.peerAddress)
  return {
    settings: settingsOf(its.settings),
    keeper: {
      get openFiles() {
        return keeper.openFiles
      },
      tidy: (olderThan) => {
        keeper.tidy(olderThan)
      },
    },
    rooms: {
      tickets: { keep: promised(rooms.tickets.keep) },
      get connections() {
        return rooms.connections
      },
      isDeaf: rooms.isDeaf,
      connect: (line, from) => {
        const connection = rooms.connect(line, from)
        return {
          said: (text) => {
            connection.said(text)
          },
          end: (lastHeard) => {
            connection.end(lastHeard)
          },
          settled: promised(() => connection.settled()),
        }
      },
      tick: () => {
        rooms.tick()
      },
      checkAll: promised(() => rooms.checkAll()),
    },
    care: { run: promised(() => care.run()), clean: promised(() => care.clean()) },
    plans: { look: promised(plans.look), run: promised(plans.run) },
    http: {
      routes: http.routes,
      fetch,
      request: (path, init) => fetch(new Request(new URL(path, 'http://localhost'), init)),
    },
    able: its.able,
    licence: licence === undefined ? undefined : licenceOf(licence),
    act: promised(its.act),
    listen: promised((where: Where) => Effect.map(its.listen(where), listeningOf)),
    stillInUse: promised(its.stillInUse),
    close: promised(() => its.close),
    effect: its,
  }
}
export function createServer({
  files,
  people,
  painter,
  workshop,
  morePages,
  outside,
  memoryForFiles,
  ...options
}: ServerOptions): Office {
  return officeOf(
    creating.createServer({
      ...options,
      files: storageFrom(files),
      people: atOnce(peopleFrom(people)),
      ...(painter === undefined ? {} : { painter: painterFrom(painter) }),
      ...(workshop === undefined ? {} : { workshop: workshopFrom(workshop) }),
      ...(morePages === undefined ? {} : { morePages: morePages.map(pageFrom) }),
      ...(outside === undefined ? {} : { outside: placeFrom(outside) }),
      ...(memoryForFiles === undefined ? {} : { memoryForFiles: memoryFrom(memoryForFiles) }),
    }),
  )
}
