import { Effect } from 'effect'
import type { DatabaseTrouble } from '../store/db/trouble.ts'
import { contractVersion, type ActionName } from '@office/core'
import { actionUse } from '../store/action-use.ts'
import { appVersion } from '../store/app-version.ts'
import type { Database, Entered, Use } from '../store/together/transaction.ts'

const most = 50_000
type Door = Use['door']
const integration = (who: Entered): string => who.app_name

export class WhoUses {
  readonly #database: Database
  readonly #now: () => Date
  readonly #known = { noted: new Map<string, string>(), first: new Map<string, string>() }
  constructor(database: Database, now: () => Date) {
    this.#database = database
    this.#now = now
  }

  versionOf(key: string, asked: string | undefined): Effect.Effect<string, DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      return (
        asked ??
        this.#known.first.get(key) ??
        (yield* this.#database.as(key, (tx, who) =>
          Effect.gen({ self: this }, function* () {
            const version =
              who.kind === 'web'
                ? contractVersion
                : ((yield* tx.one(appVersion.one, { app: integration(who) }))?.version ?? contractVersion)
            this.#keep('first', key, version)
            return version
          }),
        ))
      )
    })
  }
  called(key: string, action: ActionName, door: Door, version: string): Effect.Effect<void, DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      const day = this.#now().toISOString().slice(0, 10),
        mark = `${key} ${action} ${door} ${version}`
      if (this.#known.noted.get(mark) === day) return
      this.#keep('noted', mark, day)
      yield* this.#database.as(key, (tx, who: Entered) =>
        Effect.gen(function* () {
          if (who.kind === 'web') return
          if (door === 'http') yield* tx.tell(appVersion.keep, { app: integration(who), version })
          yield* tx.tell(actionUse.note, { app: integration(who), action, door, version })
        }),
      )
    })
  }
  #keep(which: 'noted' | 'first', key: string, value: string): void {
    const map = this.#known[which]
    map.delete(key)
    map.set(key, value)
    for (const oldest of map.keys()) {
      if (map.size <= most) break
      map.delete(oldest)
    }
  }
}
