import type { ConnectedApps } from '../access/connected-apps.ts'
import type { OpenId } from '../access/openid.ts'
import type { OwnApplications } from '../access/own-application.ts'
import type { Pace } from '../access/pace.ts'
import type { Settings } from '../access/settings.ts'
import type { SignIn } from '../access/sign-in.ts'
import type { Trials } from '../access/trials.ts'
import type { SingleUse } from '../access/single-use.ts'
import type { Desk } from '../actions/handler.ts'
import type { Registry } from '../artifacts/open-file.ts'
import type { Contract } from '../contract/published.ts'
import type { Versions } from '../contract/versions.ts'
import type { WhoUses } from '../access/who-uses.ts'

export interface Doors {
  readonly desk: Desk
  readonly signIn: SignIn
  readonly trials: Trials | undefined
  readonly settings: Settings
  readonly apps: ConnectedApps
  readonly ownApplications: OwnApplications
  readonly openIds: readonly OpenId[]
  readonly contract: Contract
  readonly versions: Versions
  readonly whoUses: WhoUses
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
