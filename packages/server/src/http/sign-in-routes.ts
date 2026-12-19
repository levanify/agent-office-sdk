import { isRefusal, refuse, type Refusal } from '@office/core'
import { Hono, type Context } from 'hono'
import { z } from 'zod'
import type { Arriving } from '../access/sign-in.ts'
import { answered, readAs } from './answers.ts'
import { broughtBack, closedHere, foundOne, intoOrganisation, withInvite, withPassword } from './arriving.ts'
import { addressOf, cookieKey, forgetKey } from './caller.ts'
import type { Doors } from './doors.ts'

const word = z.string().max(300), Signed = z.strictObject({ message: z.string().max(8_000) })
const Known = z.strictObject({ email: word, password: word }), New = z.strictObject({ key: word, email: word, name: word.min(1), password: word })
const Trial = z.strictObject({ email: word, name: word, password: word, organisation: word }), Opened = z.strictObject({ key: word })
const Chosen = z.strictObject({ arrival: word, organisation: word }), Founded = z.strictObject({ arrival: word, name: word })

export function signInRoutes(doors: Doors): Hono {
  const app = new Hono(), { signIn } = doors
  const arrived = async (c: Context, arriving: Arriving | Refusal): Promise<Response> => answered(c, isRefusal(arriving) ? arriving : { ...arriving, closed: await closedHere(doors, arriving.arrival) })
  app.post('/sign-in', async (c) => { const asked = await readAs(c, Known); return arrived(c, isRefusal(asked) ? asked : await withPassword(c, doors, asked.email, asked.password)) })
  app.post('/sign-in/new', async (c) => {
    const asked = await readAs(c, New)
    if (isRefusal(asked)) return answered(c, asked)
    if (!doors.pace.isWithin('newAccountsFromOneAddress', addressOf(c, doors))) return answered(c, refuse('too_many', 'Too many tries. Wait a minute'))
    const { key, email, name, password } = asked, isInvite = await signIn.invitation(key) !== undefined, made = await signIn.newPassword(key, email, name, password)
    const arriving = isRefusal(made) && isInvite ? await withPassword(c, doors, email, password) : made
    return arrived(c, isRefusal(arriving) ? made : isInvite ? await withInvite(doors, arriving, key) : arriving)
  })
  app.post('/sign-in/trial', async (c) => {
    const asked = await readAs(c, Trial), { trials, pace } = doors
    if (isRefusal(asked)) return answered(c, asked)
    if (trials === undefined) return answered(c, refuse('not_allowed', 'This server has no trials. Ask an administrator for an invitation'))
    if (!pace.isWithin('trialsFromOneAddress', addressOf(c, doors)) || !pace.isWithin('trialsFromEverybody', '')) return answered(c, refuse('too_many', 'Too many tries. Wait a minute'))
    return answered(c, await trials.ask(asked))
  })
  app.post('/sign-in/trial/open', async (c) => {
    const asked = await readAs(c, Opened), { trials } = doors
    if (isRefusal(asked)) return answered(c, asked)
    if (trials === undefined) return answered(c, refuse('not_allowed', 'This server has no trials. Ask an administrator for an invitation'))
    if (!doors.pace.isWithin('newAccountsFromOneAddress', addressOf(c, doors))) return answered(c, refuse('too_many', 'Too many tries. Wait a minute'))
    const opened = await trials.open(asked.key)
    return answered(c, isRefusal(opened) ? opened : await foundOne(c, doors, opened.arriving.arrival, opened.organisation))
  })
  app.post('/sign-in/organisation', async (c) => { const asked = await readAs(c, Chosen); return answered(c, isRefusal(asked) ? asked : await intoOrganisation(c, doors, asked.arrival, asked.organisation)) })
  app.post('/sign-in/back', async (c) => { const asked = await readAs(c, Chosen); return answered(c, isRefusal(asked) ? asked : await broughtBack(c, doors, asked.arrival, asked.organisation)) })
  app.post('/sign-in/found', async (c) => { const asked = await readAs(c, Founded); return answered(c, isRefusal(asked) ? asked : await foundOne(c, doors, asked.arrival, asked.name)) })
  app.get('/v1/sign-in', (c) => c.json({ with: doors.openIds.map(({ provider: { name, title } }) => ({ name, title, address: `${doors.origin}/sign-in/with/${name}` })), ...(doors.trials === undefined ? {} : { trial: { days: doors.trials.days } }) }))
  app.post('/v1/sign-in', async (c) => {
    const asked = await readAs(c, Signed)
    if (isRefusal(asked)) return answered(c, asked)
    if (!doors.pace.isWithin('peopleSignedInByOneApplication', addressOf(c, doors))) return answered(c, refuse('too_many', 'Too many people at once. Wait a minute'))
    const started = await doors.ownApplications.enter(asked.message)
    return answered(c, isRefusal(started) ? started : { token: started.key, endsAt: started.endsAt.toISOString() })
  })
  app.post('/sign-out', async (c) => {
    const key = cookieKey(c, doors)
    if (key !== undefined) await doors.settings.signOut(key)
    forgetKey(c, doors)
    return answered(c, true)
  })
  return app
}
