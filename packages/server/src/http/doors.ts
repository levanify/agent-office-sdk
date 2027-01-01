import type { PeopleShape } from '@agent-access/client/effect'
import type { Pace } from '../access/pace.ts'
import type { Settings } from '../access/settings.ts'
import type { Visitors } from '../access/visitors.ts'
import type { SingleUse } from '../access/single-use.ts'
import type { Desk } from '../actions/handler.ts'
import type { Registry } from '../artifacts/registry.ts'
import type { Contract } from '../contract/published.ts'
import type { Versions } from '../contract/versions.ts'
import type { WhoUses } from '../access/who-uses.ts'

export interface Doors {
  readonly desk: Desk
  readonly people: PeopleShape
  readonly visitors: Visitors
  readonly settings: Settings
  readonly contract: Contract
  readonly versions: Versions
  readonly whoUses: WhoUses
  readonly recheck: () => void
  readonly tickets: SingleUse<string>
  readonly types: Registry
  readonly pace: Pace
  readonly origin: string
  readonly alsoFrom: readonly string[]
  readonly addressHeader: string | undefined
  readonly version: string
  readonly inChat: string | undefined
  readonly now: () => Date
  readonly report: (error: unknown) => void
  readonly mayTryAgain: (error: unknown) => boolean
}
