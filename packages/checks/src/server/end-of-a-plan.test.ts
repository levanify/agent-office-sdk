import { isRefusal } from '@office/core'
import type { Letter, Office, Plan } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { Browser } from './browser.ts'
import { changing, goesLive, puts } from './live-person.ts'
import { pausedAfter, waitsOrEnds } from './pausing.ts'
import { PaymentCompany } from './payment-company.ts'
import {
  agentOf,
  company,
  good,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  saying,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const day = 86_400_000,
  planOf = (name: string): Plan => ({ name, files: null, agentWork: null, requests: null })
const line = (text: string) => [{ edit: 'insertLine', after: 'start', line: { text } }]

describe('a trial and what comes after it', () => {
  const clock = { now: new Date('2027-01-01T09:00:00Z') },
    letters: Letter[] = [],
    reported: unknown[] = [],
    pays = new PaymentCompany()
  let place: Place, office: Office
  const open = (): Office =>
    openOffice(place, {
      now: () => clock.now,
      report: (error) => {
        reported.push(error)
      },
      plans: {
        trial: { ...planOf('trial'), days: 14 },
        payment: pays,
        secondsForAnAnswer: 1,
        letters: (letter) => {
          letters.push(letter)
          return Promise.resolve()
        },
      },
    })
  const later = (days: number): void => {
    clock.now = new Date(clock.now.getTime() + days * day)
  }
  const looks = async (its: Company, at = office): Promise<void> => {
    await at.plans.look(its.id)
    await at.plans.run()
  }
  const inDatabase = async (its: Company): Promise<unknown> =>
    (
      await place.database.ask(
        'select o.closed_for, l.name as plan, l.ends_at is not null as ends from organisation o join plan l on l.organisation_id = o.id where o.id = $1',
        [its.id],
      )
    )[0]
  const ended = { refused: 'not_allowed', message: saying('ended on') },
    shut = { refused: 'closed' }
  beforeAll(async () => {
    place = await makePlace()
    office = open()
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const starts = async (
    name: string,
  ): Promise<{ readonly its: Company; readonly boss: Caller; readonly id: string }> => {
    const its = await company(office, name)
    return { its, boss: its.boss, id: await its.boss.note('Plan', ['one'], its.shared) }
  }

  it('V07 saves an edit that arrived before the trial ended, refuses the next one, and keeps that across a stopped server', async () => {
    const { its, boss, id } = await starts('typing'),
      agent = await agentOf(boss),
      look = await boss.read(id)
    const changeId = boss.changeId(),
      edit = {
        id,
        changeId,
        request: look['request'],
        seen: [look['seen']],
        baseRevision: numberIn(look),
        edits: line('in time'),
      }
    const pause = await pausedAfter(place, 'insert', 'change', `new.organisation_id = '${its.id}'`),
      inTime = boss.send('edit', edit)
    await pause.reached()
    later(15)
    await pause.goOn()
    good(await inTime)
    await pause.drop()
    expect(await boss.tryEdit(id, line('too late'))).toMatchObject(ended)
    expect(await agent.tryEdit(id, line('too late'))).toMatchObject(ended)
    await office.close()
    office = open()
    const again = boss.on(office)
    good(await again.send('edit', edit))
    expect(await again.tryEdit(id, line('too late'))).toMatchObject(ended)
    expect(await again.lines(id)).toEqual(['in time', 'one'])
    expect(await again.send('create', { type: 'document', title: 'New', changeId: again.changeId() })).toMatchObject(
      ended,
    )
    good(await again.send('download', { id, format: 'office' }))
  })
  it('V07 saves a typed letter that arrived before the end, and refuses the one after it on the open page', async () => {
    const { its, boss, id } = await starts('live'),
      person = goesLive(office, boss, id),
      { revision } = await person.next('welcome'),
      [first = ''] = listIn(await boss.read(id), 'text', Schema.Struct({ id: Schema.String })).map((l) => l.id)
    const pause = await pausedAfter(place, 'insert', 'change', `new.organisation_id = '${its.id}'`)
    person.say(changing(1, revision, [puts(first, 'in time')]))
    await pause.reached()
    later(15)
    await pause.goOn()
    expect((await person.next('changed')).yours).toBe(1)
    await pause.drop()
    person.say(changing(2, revision + 1, [puts(first, 'too late')]))
    expect(await person.next('refused')).toMatchObject({ turn: 2, ...ended })
    expect(await boss.lines(id)).toEqual(['in time'])
    person.leave()
  })

  it('V07 says in one line that a trial has ended, since when, and whom to ask, and that nothing can be changed now', async () => {
    const { its, boss } = await starts('told'),
      ben = await joins(office, its, 'ben', 'editor'),
      { port } = await office.listen({ port: 0 })
    const me = async (who: Caller): Promise<unknown> =>
      (await new Browser(`http://127.0.0.1:${port}`).send('GET', '/v1/me', undefined, who.shows)).json
    expect(await me(ben)).toMatchObject({ onlyReads: false })
    expect(await me(ben)).not.toHaveProperty('notice')
    const until = new Intl.DateTimeFormat('en-GB', {
      timeZone: 'UTC',
      day: 'numeric',
      month: 'long',
      year: 'numeric',
    }).format(clock.now.getTime() + 14 * day)
    later(15)
    expect(await me(ben)).toMatchObject({ onlyReads: true, notice: saying(until) })
    expect(await me(ben)).toMatchObject({ notice: saying('ask boss') })
    expect(await me(boss)).toMatchObject({ onlyReads: true, notice: saying('Take a plan') })
    pays.sells(its.id, planOf('small'))
    await looks(its)
    expect(await me(ben)).toMatchObject({ onlyReads: false })
    expect(await me(ben)).not.toHaveProperty('notice')
  })

  it('V07 looks at the company itself when a message comes, so late, repeated and swapped messages end in the plan of now', async () => {
    const { its, boss, id } = await starts('messages')
    later(20)
    expect(await boss.tryEdit(id, line('waits'))).toMatchObject(ended)
    pays.sells(its.id, planOf('small'))
    await looks(its)
    await boss.edit(id, line('goes on'))
    expect(await inDatabase(its)).toEqual({ closed_for: null, plan: 'small', ends: false })
    pays.sells(its.id, planOf('large'))
    pays.stops(its.id)
    pays.sells(its.id, planOf('middle'))
    await Promise.all([looks(its), looks(its), looks(its)])
    expect(await inDatabase(its)).toEqual({ closed_for: null, plan: 'middle', ends: false })
  })
  it('V07 keeps the newer plan when two servers handle two messages at once and the first answer is slow', async () => {
    const { its } = await starts('two-at-once'),
      other = open(),
      slow = pays.answersSlowly()
    pays.sells(its.id, planOf('old'))
    const one = looks(its)
    await slow.reached
    pays.sells(its.id, planOf('new'))
    const two = looks(its, other)
    await waitsOrEnds(place, two)
    slow.answer()
    await Promise.all([one, two])
    expect(await inDatabase(its)).toEqual({ closed_for: null, plan: 'new', ends: false })
    await other.close()
  })
  it('V07 stops changes when a payment failed and the company has no plan any more, and goes on with the next one', async () => {
    const { its, boss, id } = await starts('failed-payment')
    pays.sells(its.id, planOf('small'))
    await looks(its)
    pays.stops(its.id)
    await looks(its)
    expect(await boss.tryEdit(id, line('unpaid'))).toMatchObject(ended)
    expect(await boss.lines(id)).toEqual(['one'])
    pays.sells(its.id, planOf('small'))
    await looks(its)
    await boss.edit(id, line('paid again'))
  })

  it('V07 writes twice, locks after 90 days, brings everything back for a late payment, and deletes 30 days after the lock', async () => {
    const { its, boss, id } = await starts('forgotten'),
      ben = await joins(office, its, 'ben', 'editor'),
      mine = (): readonly Letter[] => letters.filter((l) => l.organisation === its.id)
    later(14 + 59)
    await looks(its)
    expect(mine()).toEqual([])
    later(1)
    await looks(its)
    await looks(its)
    expect(mine()).toMatchObject([
      {
        which: 'first',
        to: ['boss@example.com'],
        text: saying(
          new Intl.DateTimeFormat('en-GB', { timeZone: 'UTC', day: 'numeric', month: 'long', year: 'numeric' }).format(
            clock.now.getTime() + 30 * day,
          ),
        ),
      },
    ])
    later(23)
    await looks(its)
    expect(mine().map((l) => l.which)).toEqual(['first', 'last'])
    expect(await ben.lines(id)).toEqual(['one'])
    later(7)
    await looks(its)
    expect(pays.closed).toContain(its.id)
    expect(await boss.send('fetch', { id, what: 'content' })).toMatchObject(shut)
    expect(await office.settings.me(ben.key)).toMatchObject(shut)
    later(29)
    pays.sells(its.id, planOf('late'))
    await looks(its)
    expect(await ben.lines(id)).toEqual(['one'])
    await boss.edit(id, line('back again'))
    pays.stops(its.id)
    await looks(its)
    for (const days of [60, 23, 7]) {
      later(days)
      await looks(its)
    }
    expect(await inDatabase(its)).toEqual({ closed_for: 'ended', plan: 'late', ends: true })
    later(30)
    await looks(its)
    expect(await inDatabase(its)).toBeUndefined()
    expect(await place.database.ask('select id from artifact where id = $1', [id])).toEqual([])
  })
  it('V07 deletes and locks nothing while the payment company does not answer, however long that takes', async () => {
    const { its, boss, id } = await starts('no-answer')
    for (const days of [75, 23]) {
      later(days)
      await looks(its)
    }
    later(50)
    pays.saysNothing(true)
    for (let i = 0; i < 3; i++) {
      await looks(its)
      later(40)
    }
    expect(reported.some((e) => e instanceof Error && e.message === 'The payment company did not answer')).toBe(true)
    expect(await boss.lines(id)).toEqual(['one'])
    pays.saysNothing(false)
    pays.isPaidRightAfterClosing(its.id, planOf('at the last moment'))
    await looks(its)
    expect(await inDatabase(its)).toEqual({ closed_for: null, plan: 'at the last moment', ends: false })
    await boss.edit(id, line('paid in the second after the look'))
  })
  it('V07 never ends anything on a server that sells no plans', async () => {
    const own = openOffice(place, { now: () => clock.now }),
      its = await company(own, 'own-server'),
      id = await its.boss.note('Plan', ['one'], its.shared)
    later(1_000)
    await own.plans.look(its.id)
    await own.plans.run()
    expect(isRefusal(await its.boss.tryEdit(id, line('still here')))).toBe(false)
    await own.close()
  })
})
