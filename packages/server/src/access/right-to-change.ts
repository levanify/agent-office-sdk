import { refuse, type Refusal } from '@office/core'
import type { Entered } from '../store/together/transaction.ts'
import { inWords } from '../store/day-in-words.ts'
import type { LicenceWatch } from './licence.ts'

export interface Arrival { readonly at: Date; readonly licenceEnded: Refusal | undefined }
type Planned = Pick<Entered, 'organisation' | 'administrator' | 'plan_ends_at'>
const warnsBefore = 5 * 86_400_000
const endedText = (organisation: string, endsAt: Date): string => `The plan of ${organisation} ended on ${inWords(endsAt)}, so files cannot be changed. They can still be opened and downloaded. An administrator can take a plan, and then everything goes on`

export class RightToChange {
  readonly #licence: LicenceWatch | undefined
  readonly #now: () => Date
  constructor(licence: LicenceWatch | undefined, now: () => Date) { this.#licence = licence; this.#now = now }

  arrival(): Arrival { return { at: this.#now(), licenceEnded: this.#licence?.refusal() } }
  refusal({ at, licenceEnded }: Arrival, { organisation, plan_ends_at: endsAt }: Planned): Refusal | undefined {
    return licenceEnded ?? (endsAt !== null && endsAt <= at ? refuse('not_allowed', endedText(organisation, endsAt)) : undefined)
  }
  notice({ organisation, administrator, plan_ends_at: endsAt }: Planned, administrators: readonly string[]): string | undefined {
    const licence = this.#licence?.notice(administrator), now = this.#now()
    if (licence !== undefined || endsAt === null) return licence
    if (endsAt <= now) return `The plan of ${organisation} ended on ${inWords(endsAt)}. Files can be opened and downloaded, and not changed. ${administrator ? 'Take a plan, and everything goes on' : `For a plan, ask ${new Intl.ListFormat('en-GB', { type: 'disjunction' }).format(administrators)}`}`
    return administrator && endsAt.getTime() - now.getTime() < warnsBefore ? `The plan of ${organisation} goes until ${inWords(endsAt)}. After that, files can be opened and downloaded, and not changed` : undefined
  }
}
