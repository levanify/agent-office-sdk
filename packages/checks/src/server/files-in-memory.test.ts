import { Schema } from 'effect'
import { scheduler } from 'node:timers/promises'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { fileWorkers, joinedTypes, type Office } from '@office/server'
import { StoredEdit } from '@office/core'
import { cellsIn } from './changed-in-office.ts'
import { changing, goesLive, type LivePerson } from './live-person.ts'
import { company, idIn, makePlace, matching, openOffice, type Caller, type Company, type Place } from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
const rows = Array.from({ length: 1_000 }, (_, i) => [i, i * 2])
describe('many large files on a server with little memory', () => {
  let place: Place, office: Office, acme: Company, other: Company, used: number, freesAfter: number
  const opens = async (budget: number): Promise<Office> =>
    openOffice(place, {
      types: await joinedTypes(fontFolder),
      workshop: fileWorkers(fontFolder, () => undefined, { seconds: 300, secondsToStart: 300 }),
      memoryForFiles: {
        budget,
        ceiling: 1e9,
        used: () => used,
        pause: async () => {
          await scheduler.wait(50)
          if (--freesAfter === 0) used = 0
        },
      },
    })
  beforeEach(async () => {
    used = 0
    freesAfter = Infinity
    place = await makePlace()
    office = await opens(6e6)
    acme = await company(office, 'acme')
    other = await company(office, 'other')
  }, 120_000)
  afterEach(async () => {
    await office.close()
    await place.drop()
  })
  const makes = async (who: Caller, into: string, title: string): Promise<string> =>
    idIn(await who.do('create', { type: 'spreadsheet', title, in: into }))
  const fills = (who: Caller, id: string) => who.tryEdit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: rows }])

  const types = (text: string, id: string) =>
    changing(
      1,
      0,
      [
        Schema.decodeUnknownSync(StoredEdit)({
          edit: 'setCells',
          version: 1,
          recorded: { sheet: 'w_1', writes: [{ row: 1, column: 1, content: { typed: text } }] },
        }),
      ],
      id,
    )
  const revisions = async (id: string): Promise<readonly unknown[]> =>
    place.database.ask('select revision, change_id from change where artifact_id = $1 order by revision', [id])

  it('T06 lets go of files and opens them again without losing a change [cap:WORK-H1]', async () => {
    const all: string[] = []
    for (let i = 0; i < 12; i++) {
      const id = await makes(acme.boss, acme.shared, `Book ${i}`)
      expect(await fills(acme.boss, id)).toMatchObject({ status: 'done' })
      all.push(id)
    }
    expect(office.keeper.openFiles).toBeLessThan(all.length)
    for (const [i, id] of all.entries())
      await acme.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!C1', values: [[`now ${i}`]] }])
    expect(office.keeper.openFiles).toBeLessThan(all.length)
    for (const id of all) expect(await cellsIn(acme.boss, id, 'Sheet1!A1000:C1000')).toEqual([[999, 1998, null]])
    for (const [i, id] of all.entries())
      expect(await cellsIn(acme.boss, id, 'Sheet1!A1:C1')).toEqual([[0, 0, `now ${i}`]])
  }, 300_000)

  it('T06 P03 asks one organisation to try again when its editors hold too much, and another one works on [cap:WORK-H1]', async () => {
    const held: LivePerson[] = [],
      answers: unknown[] = []
    for (let i = 0; i < 12; i++) {
      const id = await makes(acme.boss, acme.shared, `Held ${i}`),
        live = goesLive(office, acme.boss, id)
      const first = await live.untilHeard((heard) => heard.find((m) => m.kind === 'welcome' || m.kind === 'closed'))
      if (first.kind === 'welcome') held.push(live)
      answers.push(await fills(acme.boss, id))
    }
    expect(answers[0]).toMatchObject({ status: 'done' })
    expect(answers.at(-1)).toMatchObject({ refused: 'again' })
    expect(held.length).toBeLessThan(answers.length)
    const theirs = await makes(other.boss, other.shared, 'Theirs')
    await other.boss.edit(theirs, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['works']] }])
    expect(await cellsIn(other.boss, theirs, 'Sheet1!A1:A1')).toEqual([['works']])
    for (const live of held) live.leave()
    await acme.boss.edit(await makes(acme.boss, acme.shared, 'After'), [
      { edit: 'setCells', at: 'Sheet1!A1', values: [['works']] },
    ])
  }, 300_000)

  it('T06 P03 waits for memory without a transaction, while another organisation works on, and then answers [cap:WORK-H1]', async () => {
    const mine = await makes(acme.boss, acme.shared, 'Mine'),
      theirs = await makes(other.boss, other.shared, 'Theirs')
    await office.close()
    office = await opens(6e6)
    const [me, they] = [acme.boss.on(office), other.boss.on(office)],
      writes = (text: string) => [{ edit: 'setCells', at: 'Sheet1!A1', values: [[text]] }]
    const look = await me.do('fetch', { id: mine, what: 'outline' })
    office.keeper.tidy(Infinity)
    await they.edit(theirs, writes('before'))
    used = 2e9
    const asked = {
        id: mine,
        request: idIn(look, 'request'),
        seen: [idIn(look, 'seen')],
        baseRevision: 0,
        changeId: me.changeId(),
        edits: writes('mine'),
      },
      began = Date.now()
    let answered = false
    const waiting = me.send('edit', asked).finally(() => {
      answered = true
    })
    for (let i = 0; i < 5; i++) await they.edit(theirs, writes(`during ${i}`))
    expect(answered).toBe(false)
    expect(
      await place.database.ask(
        "select pid from pg_stat_activity where datname = current_database() and state like 'idle in transaction%'",
      ),
    ).toEqual([])
    expect(await waiting).toMatchObject({ refused: 'again' })
    expect(Date.now() - began).toBeLessThan(20_000)
    expect(await revisions(mine)).toEqual([])
    const later = me.send('edit', asked)
    freesAfter = 5
    expect(await later).toMatchObject({ status: 'done', revision: 1 })
    expect(await me.send('edit', asked)).toMatchObject({ status: 'done', revision: 1 })
    const newer = await me.do('fetch', { id: mine, what: 'outline' })
    expect(
      await me.send('edit', { ...asked, request: idIn(newer, 'request'), seen: [idIn(newer, 'seen')] }),
    ).toMatchObject({ status: 'done', revision: 1 })
    expect(await revisions(mine)).toHaveLength(1)
    expect(await cellsIn(me, mine, 'Sheet1!A1:A1')).toEqual([['mine']])
    expect(await cellsIn(they, theirs, 'Sheet1!A1:A1')).toEqual([['during 4']])
  }, 300_000)

  it('T06 closes the line of an editor when there is no room, and saves what was typed once when it comes back [cap:WORK-H1]', async () => {
    const id = await makes(acme.boss, acme.shared, 'Typed')
    await office.close()
    office = await opens(6e6)
    const boss = acme.boss.on(office),
      first = goesLive(office, boss, id)
    const { generation } = await first.next('welcome'),
      change = types('typed', `${generation}-typed-once`)
    first.leave()
    await office.close()
    office = await opens(6e6)
    used = 2e9
    const back = acme.boss.on(office),
      refused = goesLive(office, back, id, 0)
    expect(await refused.next('closed')).toMatchObject({ why: 'maintenance' })
    expect(await revisions(id)).toEqual([])
    used = 0
    const again = goesLive(office, back, id, 0)
    await again.next('welcome')
    again.say(change)
    expect(await again.next('changed')).toMatchObject({ yours: 1, change: { revision: 1 } })
    again.say(change)
    expect(await again.next('changed')).toMatchObject({ yours: 1, change: { revision: 1 } })
    expect(await revisions(id)).toHaveLength(1)
    expect(await cellsIn(back, id, 'Sheet1!A1:A1')).toEqual([['typed']])
    again.leave()
  }, 300_000)

  it('T06 refuses only changes to a file that is too large, and an editor comes back with every change after a restart [cap:WORK-H1]', async () => {
    const id = await makes(acme.boss, acme.shared, 'Large')
    expect(await fills(acme.boss, id)).toMatchObject({ status: 'done' })
    const first = goesLive(office, acme.boss, id),
      { connection } = await first.next('welcome')
    await office.close()
    office = await opens(1e5)
    const small = acme.boss.on(office)
    expect(await cellsIn(small, id, 'Sheet1!A1000:B1000')).toEqual([[999, 1998]])
    expect(await small.tryEdit(id, [{ edit: 'clearCells', range: 'Sheet1!A1' }])).toMatchObject({
      refused: 'too_large',
    })
    expect(await goesLive(office, small, id).next('closed')).toEqual({
      kind: 'closed',
      why: 'no_access',
      tooLarge: true,
    })
    await place.database.ask("update artifact set settled_on = '2020-01-01' where id = $1", [id])
    expect(await cellsIn(small, id, 'Sheet1!A1000:B1000')).toEqual([[999, 1998]])
    expect(await small.do('download', { id, format: 'office' })).toMatchObject({ url: matching(/^http/u) })
    expect(await small.send('delete', { id, changeId: small.changeId() })).toMatchObject({
      status: 'waiting_for_approval',
    })
    await office.close()
    office = await opens(6e6)
    const boss = acme.boss.on(office),
      again = goesLive(office, boss, id, 0, undefined, connection),
      welcome = await again.next('welcome')
    expect(welcome).toMatchObject({ revision: 1, title: 'Large' })
    expect(welcome.reload || welcome.missed?.length === 1).toBe(true)
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!C1', values: [['after']] }])
    expect(await again.next('changed')).toMatchObject({ change: { revision: 2 } })
    expect(await cellsIn(boss, id, 'Sheet1!A1000:B1000')).toEqual([[999, 1998]])
    again.leave()
  }, 300_000)
})
