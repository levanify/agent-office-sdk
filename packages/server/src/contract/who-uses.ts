import { contractVersion, type ActionName, type Refusal } from '@office/core'
import type { Database, Entered } from '../store/db/connection.ts'
import { actionUse, appVersion, type Use } from '../store/version-use.ts'
import { daysThatCount, type Spoken, type Versions } from './versions.ts'

const most = 50_000
type Door = Use['door']
const integration = (who: Entered): string => (who.app === 'key' ? `key ${who.app_name}` : who.app)

export class WhoUses {
  readonly #database: Database
  readonly #versions: Versions
  readonly #now: () => Date
  readonly #noted = new Map<string, string>()
  readonly #first = new Map<string, string>()
  constructor(database: Database, versions: Versions, now: () => Date) { this.#database = database; this.#versions = versions; this.#now = now }

  async versionOf(key: string, asked: string | undefined): Promise<Spoken | Refusal> {
    return this.#versions.spoken(asked ?? this.#first.get(key) ?? await this.#database.as(key, async (tx, who) => {
      const version = who.kind === 'web' ? contractVersion : (await tx.one(appVersion.one, { app: integration(who) }))?.version ?? contractVersion
      this.#keep(this.#first, key, version)
      return version
    }))
  }
  async called(key: string, action: ActionName, door: Door, version: string): Promise<void> {
    const day = this.#now().toISOString().slice(0, 10), mark = `${key} ${action} ${door} ${version}`
    if (this.#noted.get(mark) === day) return
    this.#keep(this.#noted, mark, day)
    await this.#database.as(key, async (tx, who: Entered) => {
      if (who.kind === 'web') return
      if (door === 'http') await tx.tell(appVersion.keep, { app: integration(who), version })
      await tx.tell(actionUse.note, { app: integration(who), action, door, version })
    })
  }
  stillInUse(): Promise<readonly Use[]> { return this.#database.whoUses(daysThatCount) }
  #keep(map: Map<string, string>, key: string, value: string): void {
    map.delete(key)
    map.set(key, value)
    for (const oldest of map.keys()) { if (map.size <= most) break; map.delete(oldest) }
  }
}
