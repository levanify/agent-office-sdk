import type { ConnectedApps } from '../access/connected-apps.ts'
import type { OpenId } from '../access/openid.ts'
import type { OwnApplications } from '../access/own-application.ts'
import type { Settings } from '../access/settings.ts'
import type { SignIn } from '../access/sign-in.ts'
import type { Desk } from '../actions/handler.ts'
import type { Registry } from '../artifacts/open-file.ts'
import type { Contract } from '../contract/published.ts'
import type { Tickets } from '../live/tickets.ts'
import type { Pace } from './pace.ts'

export interface Doors {
  readonly desk: Desk
  readonly signIn: SignIn
  readonly settings: Settings
  readonly apps: ConnectedApps
  readonly ownApplications: OwnApplications
  readonly openIds: readonly OpenId[]
  readonly contract: Contract
  readonly tickets: Tickets
  readonly types: Registry
  readonly pace: Pace
  readonly origin: string
  readonly alsoFrom: readonly string[]
  readonly version: string
  readonly now: () => Date
  readonly report: (error: unknown) => void
  readonly mayTryAgain: (error: unknown) => boolean
}
