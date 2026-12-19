import type { Letter, Office, PlanOptions } from '@office/server'
import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { Browser, type Page } from './browser.ts'
import { anyText, makePlace, openOffice, saying, type Place } from './test-office.ts'

const password = 'a long enough one', trial = { name: 'Trial', files: 100, people: 5, agentWork: 200, requests: null, days: 14 }, minute = 60_000
const post = { isDown: false, letters: new Array<Letter>(), time: 0 }
const letters = (letter: Letter): Promise<void> => { if (post.isDown) return Promise.reject(new Error('The post is closed')); post.letters.push(letter); return Promise.resolve() }
const asked = (email: string, more: Readonly<Record<string, string>> = {}) => ({ email, name: 'Ana', password, organisation: 'Acme Foods', ...more })
const keyIn = (letter: Letter | undefined): string => /#trial=(\S+)/.exec(letter?.text ?? '')?.[1] ?? ''

describe('signing up for a trial', () => {
  let place: Place, office: Office, origin: string, port: number
  const noted: unknown[] = []
  const opens = async (plans: PlanOptions | undefined): Promise<void> => {
    office = openOffice(place, { origin, now: () => new Date(Date.now() + post.time), report: (error) => { noted.push(error) }, ...(plans === undefined ? {} : { plans }) })
    await office.listen({ port })
  }
  const asks = (wants: unknown, web = new Browser(origin)): Promise<Page> => web.post('/sign-in/trial', wants), opening = (key: string, web = new Browser(origin)): Promise<Page> => web.post('/sign-in/trial/open', { key })
  const forget = (): Promise<unknown> => place.database.ask("delete from single_use where kind = 'asked'")
  const everything = async (): Promise<unknown> => Promise.all(['person', 'password', 'organisation', 'member', 'session', 'plan'].map(async (table) => [table, await place.database.ask(`select count(*)::int as n from ${table}`)]))
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place);
    ({ port } = await first.listen({ port: 0 }))
    await first.close()
    origin = `http://127.0.0.1:${port}`
    await opens({ trial, letters })
  }, 240_000)
  beforeEach(async () => { await forget(); post.letters = []; post.isDown = false; post.time += minute })
  afterAll(async () => { await office.close(); await place.drop() })

  it('P01 V06 makes an account and an organisation with a trial for somebody new, after they have opened the link in their email', async () => {
    const before = await everything(), web = new Browser(origin)
    expect((await web.get('/v1/sign-in')).json).toEqual({ with: [], trial: { days: 14 } })
    expect((await asks(asked('Ana@Acme.Test '))).status).toBe(200)
    expect(await everything()).toEqual(before)
    const [letter] = post.letters, key = keyIn(letter)
    expect(post.letters).toEqual([{ which: 'trial', organisation: undefined, to: ['ana@acme.test'], subject: anyText(), text: saying(`${origin}/#trial=`) }])
    expect(await place.database.ask("select print, sealed from single_use where sealed like '%acme%' or print = $1", [key])).toEqual([])
    expect((await opening(key, web)).status).toBe(200)
    expect((await web.get('/v1/me')).json).toMatchObject({ person: { name: 'Ana', email: 'ana@acme.test' }, organisation: { name: 'Acme Foods' }, administrator: true })
    expect((await web.get('/v1/organisation')).json).toMatchObject({ plan: 'Trial', endsAt: anyText(), files: { used: 0, most: 100 }, people: { used: 1, most: 5 } })
    const again = new Browser(origin), { arrival, organisations } = z.object({ arrival: z.string(), organisations: z.array(z.object({ id: z.string(), name: z.string() })) }).parse((await again.post('/sign-in', { email: 'ana@acme.test', password })).json)
    expect([arrival.length > 20, organisations.map((o) => o.name)]).toEqual([true, ['Acme Foods']])
  })
  it('P01 takes a link once, and not after a day', async () => {
    await asks(asked('once@acme.test'))
    const key = keyIn(post.letters[0]), both = await Promise.all([opening(key), opening(key)])
    expect(both.map((p) => p.status).sort((a, b) => a - b)).toEqual([200, 403])
    expect(await place.database.ask("select count(*)::int as n from organisation o join member m on m.organisation_id = o.id join person p on p.id = m.person_id where p.email = 'once@acme.test'")).toEqual([{ n: 1 }])
    await asks(asked('late@acme.test'))
    await place.database.ask("update single_use set ends_at = now() - interval '1 second' where kind = 'trial'")
    expect((await opening(keyIn(post.letters[1]))).json).toEqual({ error: { refused: 'not_allowed', message: saying('used already, or it has ended') } })
    expect((await opening('one_guessed')).status).toBe(403)
  })
  it('P08 answers the same whether an address has an account or not, and tells only the owner of the address', async () => {
    const known = await asks(asked('ana@acme.test', { password: 'somebody else thinks of one' })), fresh = await asks(asked('nobody@acme.test'))
    expect([known.status, known.text]).toEqual([fresh.status, fresh.text])
    expect(post.letters.map(({ which, to }) => [which, to])).toEqual([['account', ['ana@acme.test']], ['trial', ['nobody@acme.test']]])
    expect(keyIn(post.letters[0])).toBe('')
    expect((await new Browser(origin).post('/sign-in', { email: 'ana@acme.test', password })).status).toBe(200)
  })
  it('P08 writes to one address once in ten minutes, however often it is asked, and puts no word of the one who asks into the letter', async () => {
    const answers = await Promise.all(Array.from({ length: 5 }, () => asks(asked('quiet@acme.test', { name: 'Buy plums at evil.test', organisation: 'http://evil.test' }))))
    expect(answers.map((p) => p.status)).toEqual([200, 200, 200, 200, 200])
    expect(post.letters).toHaveLength(1)
    expect(JSON.stringify(post.letters)).not.toContain('evil')
    await place.database.ask("update single_use set ends_at = now() where kind = 'asked'")
    await asks(asked('quiet@acme.test'))
    expect(post.letters).toHaveLength(2)
  })
  it('P01 lets somebody try again at once when the letter could not be sent', async () => {
    post.isDown = true
    expect((await asks(asked('retry@acme.test'))).json).toMatchObject({ error: { refused: 'again' } })
    expect(noted.splice(0)).toHaveLength(1)
    post.isDown = false
    expect((await asks(asked('retry@acme.test'))).status).toBe(200)
    expect((await opening(keyIn(post.letters[0]))).status).toBe(200)
  })
  it('P01 gives an account that came into being in the meantime to nobody else', async () => {
    await asks(asked('race@acme.test', { password: 'the first password' }))
    await forget()
    await asks(asked('race@acme.test', { password: 'the second password' }))
    const [one, two] = post.letters.map(keyIn)
    expect((await opening(one ?? '')).status).toBe(200)
    expect((await opening(two ?? '')).json).toMatchObject({ error: { refused: 'not_allowed', message: saying('There is an account') } })
    expect((await new Browser(origin).post('/sign-in', { email: 'race@acme.test', password: 'the second password' })).status).toBe(403)
  })
  it.each([['an address', { email: 'ana' }], ['two addresses', { email: 'a@acme.test, b@acme.test' }], ['a name', { name: ' ' }], ['an organisation', { organisation: '' }], ['a long name of it', { organisation: 'x'.repeat(101) }], ['a password', { password: 'short' }]])('P01 says what is missing: %s', async (_what, wrong) => {
    expect((await asks(asked('new@acme.test', wrong))).json).toMatchObject({ error: { refused: 'invalid' } })
    expect(post.letters).toEqual([])
  })
  it('V11 stops one address of the internet that asks for many', async () => {
    const answers = await Promise.all(Array.from({ length: 14 }, (_, n) => asks(asked(`many${n}@acme.test`)))), refused = answers.filter((p) => p.status === 429)
    expect([refused.length >= 4, post.letters.length <= 10]).toEqual([true, true])
  })
  it('V02 offers and makes no trial on a server without one, also with a link from before', async () => {
    await asks(asked('before@acme.test'))
    const key = keyIn(post.letters[0])
    expect(key).not.toBe('')
    for (const plans of [undefined, { trial }]) {
      await office.close()
      await opens(plans)
      const before = await everything()
      expect((await new Browser(origin).get('/v1/sign-in')).json).toEqual({ with: [] })
      for (const page of [await asks(asked('off@acme.test')), await opening(key)]) expect(page.json).toEqual({ error: { refused: 'not_allowed', message: saying('no trials') } })
      expect(await everything()).toEqual(before)
    }
  })
})
