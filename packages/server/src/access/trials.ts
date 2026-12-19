import { isRefusal, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { door } from '../store/together/door.ts'
import { freshId, printOf, type Database } from '../store/together/transaction.ts'
import { hashPassword } from './password.ts'
import type { Arriving, SignIn } from './sign-in.ts'
import { SingleUse } from './single-use.ts'

const linkSeconds = 86_400, nextLetterSeconds = 600, shortest = 12
const Wish = z.object({ email: z.string(), name: z.string(), organisation: z.string(), subject: z.string(), salt: z.string(), hash: z.string() }).readonly()
export interface WantsTrial { readonly email: string; readonly name: string; readonly password: string; readonly organisation: string }
export interface TrialLetter { readonly which: 'trial' | 'account'; readonly organisation: undefined; readonly to: readonly string[]; readonly subject: string; readonly text: string }
export interface TrialsNeed { readonly database: Database; readonly signIn: SignIn; readonly origin: string; readonly days: number; readonly send: (letter: TrialLetter) => Promise<void>; readonly report: (error: unknown) => void }

export class Trials {
  readonly days: number
  readonly #its: TrialsNeed
  readonly #wishes: SingleUse<z.infer<typeof Wish>>
  constructor(its: TrialsNeed) { this.#its = its; this.days = its.days; this.#wishes = new SingleUse(its.database, 'trial', linkSeconds, Wish) }

  async ask(wants: WantsTrial): Promise<true | Refusal> {
    const email = wants.email.trim().toLowerCase(), name = wants.name.trim(), organisation = wants.organisation.trim(), { database, report } = this.#its
    if (!z.email().max(300).safeParse(email).success) return refuse('invalid', 'This is not an email address')
    if (name === '') return refuse('invalid', 'Write your name')
    if (organisation === '' || organisation.length > 100) return refuse('invalid', 'The name of an organisation has 1 to 100 characters')
    if (wants.password.length < shortest) return refuse('invalid', `A password needs at least ${shortest} characters`)
    const turn = printOf(`letter about a trial to ${email}`), wish = { email, name, organisation, subject: freshId('p'), ...await hashPassword(wants.password) }
    if ((await database.atTheDoor((tx) => tx.one(door.firstForAWhile, { print: turn, seconds: nextLetterSeconds })))?.first !== true) return true
    try { await this.#write(email, wish) } catch (error) {
      report(error)
      await database.atTheDoor((tx) => tx.one(door.takeOnce, { print: turn, kind: 'asked' }))
      return refuse('again', 'We could not send the letter. Try again in a few minutes')
    }
    return true
  }
  async open(key: string): Promise<{ readonly arriving: Arriving; readonly organisation: string } | Refusal> {
    const wish = await this.#wishes.take(key)
    if (wish === undefined) return refuse('not_allowed', 'This link was used already, or it has ended. If you have not used it, ask for a new one')
    const arriving = await this.#its.signIn.signUp(wish)
    return isRefusal(arriving) ? arriving : { arriving, organisation: wish.organisation }
  }
  async #write(email: string, wish: z.infer<typeof Wish>): Promise<void> {
    const { database, origin, days, send } = this.#its, isKnown = (await database.atTheDoor((tx) => tx.one(door.hasAccount, { email })))?.known === true, letter = { organisation: undefined, to: [email] } as const
    if (isKnown) { await send({ ...letter, which: 'account', subject: 'You have an account already', text: `Somebody asked for a trial of Agent Office with this address. It has an account already, so nothing was made. Sign in here: ${origin}/\n\nIf it was not you, you need not do anything.` }); return }
    const link = `${origin}/#${new URLSearchParams({ trial: await this.#wishes.keep(wish) }).toString()}`
    await send({ ...letter, which: 'trial', subject: 'Open your trial of Agent Office', text: `Open this link to begin your trial. It works once, for one day:\n${link}\n\nThe trial is for ${days} days, without a payment card.\n\nIf it was not you who asked, you need not do anything. Without the link nothing is made.` })
  }
}
