import type { Effect } from 'effect'
import type { Failure } from './failure.ts'
import { promised } from './page-runner.ts'
import type { Loaded, Resource, Shelf } from './resource.ts'
import type { Store } from './store.ts'

type Seen<T> = Pick<Store<Loaded<T>>, 'view' | 'subscribe'>

export const asPromise =
  <Given extends readonly unknown[], T>(work: (...given: Given) => Effect.Effect<T, Failure>) =>
  (...given: Given): Promise<T> =>
    promised(work(...given))

export interface PublishedResource<T> extends Seen<T> {
  readonly watched: boolean
  readonly finished: boolean
  readonly near: () => void
  readonly expire: () => void
  readonly clear: () => void
  readonly refresh: () => Promise<void>
}
export const publishedResource = <T>(resource: Resource<T>): PublishedResource<T> => ({
  get watched() {
    return resource.watched
  },
  get finished() {
    return resource.finished
  },
  view: resource.view,
  subscribe: resource.subscribe,
  near: resource.near,
  expire: resource.expire,
  clear: resource.clear,
  refresh: asPromise(() => resource.refresh),
})

export interface PublishedShelf<T> {
  readonly of: (key: string) => PublishedResource<T>
  readonly near: (key: string) => void
  readonly clear: (wanted?: (key: string) => boolean) => void
  readonly isWatched: (key: string) => boolean
  readonly watched: readonly string[]
  readonly refresh: (wanted?: (key: string) => boolean) => Promise<void>
}
export function publishedShelf<T>(shelf: Shelf<T>): PublishedShelf<T> {
  const given = new WeakMap<Resource<T>, PublishedResource<T>>()
  return {
    of: (key) => {
      const resource = shelf.of(key),
        found = given.get(resource) ?? publishedResource(resource)
      given.set(resource, found)
      return found
    },
    near: shelf.near,
    clear: shelf.clear,
    isWatched: shelf.isWatched,
    get watched() {
      return shelf.watched
    },
    refresh: asPromise(shelf.refresh),
  }
}
