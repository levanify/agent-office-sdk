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

  async versionOf(key: string, asked: string | undefined): Promise<string> {
    return (
      asked ??
      this.#known.first.get(key) ??
      this.#database.as(key, async (tx, who) => {
        const version =
          who.kind === 'web'
            ? contractVersion
            : ((await tx.one(appVersion.one, { app: integration(who) }))?.version ?? contractVersion)
        this.#keep('first', key, version)
        return version
      })
    )
  }
  async called(key: string, action: ActionName, door: Door, version: string): Promise<void> {
    const day = this.#now().toISOString().slice(0, 10),
      mark = `${key} ${action} ${door} ${version}`
    if (this.#known.noted.get(mark) === day) return
    this.#keep('noted', mark, day)
    await this.#database.as(key, async (tx, who: Entered) => {
      if (who.kind === 'web') return
      if (door === 'http') await tx.tell(appVersion.keep, { app: integration(who), version })
      await tx.tell(actionUse.note, { app: integration(who), action, door, version })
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
