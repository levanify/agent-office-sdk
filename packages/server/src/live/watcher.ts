import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { Going } from '../store/together/going.ts'
import type { Database, Transaction } from '../store/together/transaction.ts'
import { watching } from '../store/together/watching.ts'

interface Space {
  readonly name: string
  readonly revision: number
}
interface Seen {
  readonly spaces: ReadonlyMap<string, Space>
  readonly access: string
  readonly shared: string
  readonly open: string
}
export interface Told {
  readonly began: () => void
  readonly changed: (workspaces: readonly string[]) => void
  readonly ended: () => void
}
const pause = 1_000

const look = Effect.fn('look')(function* (
  tx: Transaction,
  before: Seen | undefined,
): Effect.fn.Return<{ readonly now: Seen; readonly changed: readonly string[] | undefined }, Trouble> {
  const spaces = new Map(
      (yield* tx.all(watching.spaces, {})).map(({ id, name, revision }) => [id, { name, revision }]),
    ),
    { access, shared } = (yield* tx.one(watching.around, {})) ?? { access: '', shared: '' }
  const isSame =
    before?.access === access && [...spaces].every(([id, { revision }]) => before.spaces.get(id)?.revision === revision)
  const open = isSame ? before.open : ((yield* tx.one(watching.open, {}))?.print ?? ''),
    now: Seen = { spaces, access, shared, open }
  if (before === undefined) return { now, changed: undefined }
  if (
    (access !== before.access && open !== before.open) ||
    shared !== before.shared ||
    [...spaces].some(([id, { name }]) => before.spaces.get(id)?.name !== name) ||
    spaces.size !== before.spaces.size
  )
    return { now, changed: [] }
  let changed: readonly string[] = []
  for (const [workspace, { revision }] of spaces) {
    const since = before.spaces.get(workspace)?.revision ?? revision
    if (revision !== since && (yield* tx.one(watching.seen, { workspace, since }))?.seen === true)
      changed = [...changed, workspace]
  }
  return { now, changed: changed.length === 0 ? undefined : changed }
})

export class Watcher {
  readonly #database: Database
  readonly #key: string
  readonly #told: Told
  #seen: Seen | undefined
  #organisation: string | undefined
  readonly #looking = new Going<void, Trouble>()
  #asked = false
  #last = 0
  constructor(database: Database, key: string, told: Told) {
    this.#database = database
    this.#key = key
    this.#told = told
  }

  get organisation(): string | undefined {
    return this.#organisation
  }
  ask(now: number): Effect.Effect<void, Trouble> {
    return Effect.suspend(() => {
      this.#asked = true
      return this.tick(now)
    })
  }
  tick(now: number): Effect.Effect<void, Trouble> {
    return Effect.suspend(() =>
      !this.#asked || now - this.#last < pause ? Effect.void : this.#looking.join('all', this.look(now)),
    )
  }
  look(now: number): Effect.Effect<void, Trouble> {
    return Effect.gen({ self: this }, function* () {
      this.#asked = false
      this.#last = now
      const before = this.#seen
        const { now: seen, changed } = yield* this.#database.as(this.#key, (tx, who) => {
          this.#organisation = who.organisation_id
          return look(tx, before)
        })
        this.#seen = seen
        if (before === undefined) this.#told.began()
        else if (changed !== undefined) this.#told.changed(changed)
    }).pipe(
      Effect.catchTag('DoorShut', ({ reason }) =>
        Effect.sync(() => {
          if (reason === 'moving' || reason === 'unsure') this.#asked = true
          else this.#told.ended()
        }),
      ),
    )
  }
}
