import { Effect, Schema } from 'effect'
import { giving } from '@office/core'
import type { Entry, EntryKind, Extension, Found, Known, Lately, Listing, Order } from './library.ts'
import type { Work } from './page-runner.ts'
import type { Store } from './store.ts'
import type { Wire } from './wire.ts'

const most = 2_000
const onePage = 500
const mostLooked = 200
const maybe = Schema.optional(Schema.String)
const Inside = giving({
  items: Schema.optional(
    Schema.Array(
      giving({ id: Schema.String, type: Schema.String, title: Schema.String, at: maybe, by: maybe, review: maybe }),
    ),
  ),
  next: maybe,
})

export class LibraryReader<E extends Extension = never> {
  readonly #wire: Wire
  readonly #kinds: readonly EntryKind<E>[]
  readonly #entries: Store<ReadonlyMap<string, Known<E>>>
  readonly #order: Store<Order>
  constructor(
    wire: Wire,
    kinds: readonly EntryKind<E>[],
    entries: Store<ReadonlyMap<string, Known<E>>>,
    order: Store<Order>,
  ) {
    this.#wire = wire
    this.#kinds = kinds
    this.#entries = entries
    this.#order = order
  }
  readonly #entriesFrom = (
    items: readonly (Lately & { readonly id: string; readonly type: string; readonly title: string })[],
  ): readonly Entry<E>[] =>
    items.flatMap(({ id, type, title, at, by, review }) => {
      const kind = this.#kinds.find((kind) => kind === type)
      return kind === undefined ? [] : [{ id, kind, title, at, by, review }]
    })
  readonly workspaces: Work<readonly Entry<E>[]> = Effect.suspend(() =>
    Effect.map(this.#wire.calls.act('search', { limit: 1 }), ({ results }) =>
      this.#known(
        undefined,
        this.#entriesFrom(results).filter((entry) => entry.kind === 'workspace'),
      ),
    ),
  )
  readonly pages = (
    id: string,
    place?: 'bin' | 'shared',
    soon?: (entries: readonly Entry<E>[]) => void,
  ): Work<Listing<E>> => {
    const from = (before: readonly Entry<E>[], after: string | undefined): Work<Listing<E>> =>
      Effect.flatMap(
        this.#wire.calls.ask(
          'fetch',
          {
            id,
            what: 'items',
            limit: onePage,
            ...(place === undefined ? {} : { place }),
            ...(after === undefined ? {} : { after }),
          },
          Inside,
        ),
        ({ items = [], next }): Work<Listing<E>> => {
          const entries = [...before, ...this.#entriesFrom(items)]
          if (next === undefined || entries.length >= most) return Effect.succeed({ entries, more: next !== undefined })
          if (entries.length === onePage) soon?.(entries)
          return from(entries, next)
        },
      )
    return from([], undefined)
  }
  readonly list = (id: string, soon?: (part: Listing<E>) => void): Work<Listing<E>> =>
    Effect.map(
      this.pages(id, undefined, (first) => {
        if (this.#order.view() === 'name') soon?.({ entries: this.#known(id, first), more: false, coming: true })
      }),
      ({ entries, more }) => {
        if (!more)
          this.note(
            [...this.#entries.view().values()]
              .filter((entry) => entry.parent === id && !entries.some((e) => e.id === entry.id))
              .map((entry) => ({ ...entry, parent: undefined })),
          )
        return { entries: this.#known(id, entries), more }
      },
    )
  readonly find = (query: string): Work<readonly Found<E>[]> =>
    Effect.map(this.#wire.calls.act('search', { query, limit: 50 }), ({ results }) =>
      results.flatMap(({ type, ...found }) => {
        const kind = this.#kinds.find((kind) => kind === type)
        return kind === undefined ? [] : [{ ...found, kind, place: found.place, text: found.text }]
      }),
    )
  readonly pathTo = (id: string): Work<readonly Entry<E>[]> =>
    Effect.gen({ self: this }, function* () {
      const known = this.pathKnown(id)
      if (known !== undefined) return known
      let open: readonly Entry<E>[] = yield* this.workspaces
      for (let looked = 0; looked < mostLooked && open.length > 0; looked += open.length) {
        const lists = yield* Effect.forEach(open, (entry) => this.list(entry.id), { concurrency: 'unbounded' }),
          found = this.pathKnown(id)
        if (found !== undefined) return found
        open = lists.flatMap((list) => list.entries.filter((entry) => entry.kind === 'folder'))
      }
      return []
    })
  pathKnown(id: string): readonly Entry<E>[] | undefined {
    let at = this.#entries.view().get(id),
      path: readonly Entry<E>[] = []
    while (at !== undefined) {
      path = [at, ...path]
      if (at.kind === 'workspace') return path
      at = at.parent === undefined ? undefined : this.#entries.view().get(at.parent)
    }
    return undefined
  }
  #known(parent: string | undefined, entries: readonly Entry<E>[]): readonly Entry<E>[] {
    this.note(entries.map((entry) => ({ ...entry, parent })))
    return entries
  }
  readonly note = (entries: readonly Known<E>[]): void => {
    const before = this.#entries.view(),
      fresh = entries.filter((entry) => {
        const old = before.get(entry.id)
        return old?.title !== entry.title || old.parent !== entry.parent || old.kind !== entry.kind
      })
    if (fresh.length > 0)
      this.#entries.put(new Map([...before, ...fresh.map((entry): [string, Known<E>] => [entry.id, entry])]))
  }
}
