import { Effect } from 'effect'
import type { People, ProjectOptions } from '@agent-access/client'
import type { RustModule } from '@office/sheet'
import type { FontBook } from '@office/draw'
import type { Served } from '../artifacts/open-file.ts'
import type { Announced } from '../contract/announced.ts'
import * as joining from '../deploy/joined-types.ts'
import * as kept from '../deploy/kept-promises.ts'
import * as databases from '../deploy/local-database.ts'
import { pdfReading as reading } from '../deploy/pdf-reading.ts'
import { rustEngineAt as engineAt } from '../deploy/rust-engine.ts'
import * as locally from '../deploy/start-locally.ts'
import * as starting from '../deploy/start-server.ts'
import { officeOf, peopleFrom, type Office } from './office.ts'
import { promised } from './promised.ts'
import { bucketFrom, type Bucket } from './storage.ts'
import { asItCame } from '../store/db/trouble.ts'

type Peopled<T> = Omit<T, 'people'> & { readonly people: (project: ProjectOptions) => People }
export type StartOptions = Peopled<starting.StartOptions>
export type LocalOptions = Peopled<locally.LocalOptions>
export interface Started {
  readonly office: Office
  readonly address: string
}
export interface PromisePlace extends Omit<kept.PromisePlace, 'bucket'> {
  readonly bucket?: Bucket | undefined
}
const whoFrom =
  (people: StartOptions['people']): starting.StartOptions['people'] =>
  (project) =>
    Effect.suspend(() => peopleFrom(people(project)))
const startedOf = ({ office, address }: starting.Started): Started => ({ office: officeOf(office), address })
export const startServer = async ({ people, ...options }: StartOptions): Promise<Started> =>
  startedOf(await Effect.runPromise(asItCame(starting.startServer({ ...options, people: whoFrom(people) }))))
export const startLocally = async ({ people, ...options }: LocalOptions): Promise<Started> =>
  startedOf(await Effect.runPromise(asItCame(locally.startLocally({ ...options, people: whoFrom(people) }))))

export const mustBeOwn = promised(databases.mustBeOwn)
export const startLocalDatabase = promised(databases.startLocalDatabase)
export const pdfReading = promised(reading)
export const rustEngineAt = promised(engineAt)
export const joinedTypes = <Additional extends Served = never>(
  fontFolder: URL,
  additional?: (fonts: FontBook) => readonly Additional[],
  engine?: RustModule,
) => Effect.runPromise(asItCame(joining.joinedTypes(fontFolder, additional, engine)))

const placeOf = ({ owner, beside, bucket }: PromisePlace): kept.PromisePlace => ({
  owner,
  beside,
  bucket: bucket === undefined ? undefined : bucketFrom(bucket),
})
export const ownList = promised(kept.ownList)
export const promisesAt = promised((place: PromisePlace, announced: Announced) =>
  kept.promisesAt(placeOf(place), announced),
)
export const writeDown = promised((place: PromisePlace, promises: kept.Promises) =>
  kept.writeDown(placeOf(place), promises),
)
export const mustKeep = (promises: kept.Promises, able: readonly string[]): void => {
  Effect.runSync(kept.mustKeep(promises, able))
}
