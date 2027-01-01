import { Result, Schema } from 'effect'
import { contractVersion, isRefusal, refuse, type ActionName, type Refusal } from '@office/core'
import type { Body, OldVersion } from './old-versions.ts'

const monthsItLives = 24,
  daysBeforeAnActionGoes = 400
const laterBy = (date: string, months: number): Date => {
  const day = new Date(`${date}T00:00:00Z`)
  day.setUTCMonth(day.getUTCMonth() + months)
  return day
}

export interface Spoken {
  readonly version: string
  readonly request: (action: ActionName, input: unknown) => unknown
  readonly answer: (action: ActionName, answer: Body | Refusal) => Body | Refusal
  readonly headers: ReadonlyMap<string, string>
}

export class WrongVersions extends Schema.TaggedError<WrongVersions, { readonly brand: unique symbol }>()(
  'WrongVersions',
  {
    message: Schema.String,
    code: Schema.Literals(['order', 'too_early']),
  },
) {}
function inOrder(old: readonly OldVersion[], dates: readonly string[]): Result.Result<void, WrongVersions> {
  for (const [i, { version, replaced, ends }] of old.entries()) {
    if (version >= (dates[i + 1] ?? '') || replaced < (dates[i + 1] ?? ''))
      return Result.fail(
        new WrongVersions({ code: 'order', message: `The old version ${version} is not in its place in the list` }),
      )
    if (ends !== undefined && new Date(ends) < laterBy(replaced, monthsItLives))
      return Result.fail(
        new WrongVersions({
          code: 'too_early',
          message: `We promised to answer the version ${version} for ${monthsItLives} months after its replacement`,
        }),
      )
  }
  return Result.void
}
export class Versions {
  readonly #old: readonly OldVersion[]
  readonly #now: () => Date
  constructor(old: readonly OldVersion[], now: () => Date) {
    Result.getOrThrow(inOrder(old, [...old.map((o) => o.version), contractVersion]))
    this.#old = old
    this.#now = now
  }
  get all(): readonly string[] {
    return [...this.#old.map((o) => o.version), contractVersion]
  }
  spoken(version: string): Spoken | Refusal {
    const at = this.#old.findIndex((o) => o.version === version),
      steps = at < 0 ? [] : this.#old.slice(at)
    if (at < 0 && version !== contractVersion)
      return refuse(
        'unsupported',
        `We do not speak the version ${version.slice(0, 20)}. We speak ${this.all.join(', ')}`,
      )
    return {
      version,
      headers: this.#headers(version, steps[0]),
      request: (action, input) => steps.reduce((asked, step) => step.request(action, asked), input),
      answer: (action, answer) =>
        isRefusal(answer)
          ? steps.reduceRight((said, step) => step.refusal(action, said), answer)
          : steps.reduceRight((said, step) => step.reply(action, said), answer),
    }
  }
  #headers(version: string, old: OldVersion | undefined): ReadonlyMap<string, string> {
    const headers = new Map([['x-office-version', version]])
    if (old === undefined || (old.ends === undefined && this.#now() < laterBy(old.replaced, monthsItLives)))
      return headers
    headers.set('deprecation', `@${new Date(`${old.replaced}T00:00:00Z`).getTime() / 1_000}`)
    if (old.ends !== undefined) headers.set('sunset', new Date(`${old.ends}T00:00:00Z`).toUTCString())
    return headers
  }
}
export const daysThatCount = daysBeforeAnActionGoes
