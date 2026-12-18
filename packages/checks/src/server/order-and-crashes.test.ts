import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { isRefusal, refuse } from '@office/core'
import { agentOf, company, idIn, joins, makePlace, numberIn, openOffice, type Caller, type Company, type Place } from './test-office.ts'
import type { Office } from '@office/server'

const numbers = (n: number): readonly number[] => Array.from({ length: n }, (_, i) => i)
describe('order, crashes and several servers', () => {
  let place: Place, office: Office, acme: Company
  const quiet = { report: () => undefined }
  beforeAll(async () => { place = await makePlace(); office = openOffice(place, quiet); acme = await company(office, 'acme') }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })
  const revisions = async (id: string): Promise<readonly number[]> => (await place.database.ask("select revision::int as r from change where artifact_id = $1 and branch = 'main' order by revision", [id])).map((r) => Number(r['r']))
  const add = (who: Caller, id: string, text: string, changeId = who.changeId()) => who.tryEdit(id, [{ edit: 'insertLine', after: 'start', line: { text } }], { changeId })

  it('E08 gives many edits at the same moment one order without gaps', async () => {
    const id = await acme.boss.note('Crowd', [], acme.shared), people = await Promise.all(numbers(6).map((n) => joins(office, acme, `p${n}`, 'editor')))
    const done = await Promise.all(people.flatMap((who, p) => numbers(8).map((n) => add(who, id, `${p}/${n}`))))
    const saved = done.filter((d) => !isRefusal(d)), lines = await acme.boss.lines(id)
    expect(await revisions(id)).toEqual(numbers(saved.length).map((n) => n + 1))
    expect(new Set(lines).size).toBe(saved.length)
    expect(saved.length).toBeGreaterThan(0)
    expect(done.filter(isRefusal).every((r) => r.refused === 'changed_since')).toBe(true)
  })
  it('T07 saves nothing twice when one call arrives ten times at once', async () => {
    const id = await acme.boss.note('Ten times', [], acme.shared), look = await acme.boss.read(id), input = { id, changeId: acme.boss.changeId(), request: idIn(look, 'request'), seen: [idIn(look, 'seen')], baseRevision: 0, edits: [{ edit: 'insertLine', after: 'start', line: { text: 'once' } }] }
    const all = await Promise.all(numbers(10).map(() => acme.boss.send('edit', input)))
    expect(new Set(all.map((a) => (isRefusal(a) ? a.message : a['change']))).size).toBe(1)
    expect([await acme.boss.lines(id), await revisions(id)]).toEqual([['once'], [1]])
  })
  it('E09 loses nothing that was confirmed when the database drops connections at any moment', async () => {
    const id = await acme.boss.note('Cut off', [], acme.shared), confirmed: string[] = [], stop = { now: false }
    const cutting = (async () => { while (!stop.now) { await place.database.ask("select pg_terminate_backend(pid) from pg_stat_activity where datname = current_database() and usename = 'office_app' and random() < 0.5"); await place.database.ask('select pg_sleep(0.007)') } })()
    for (const n of numbers(60)) {
      const changeId = acme.boss.changeId()
      for (let turn = 0; turn < 60; turn++) {
        const said = await add(acme.boss, id, `line ${n}`, changeId).catch((error: unknown) => refuse('moved', String(error)))
        if (!isRefusal(said)) { confirmed.push(`line ${n}`); break }
      }
    }
    stop.now = true
    await cutting
    const fresh = openOffice(place, { ...quiet, server: 'fresh' })
    expect(confirmed.length).toBeGreaterThan(50)
    const inMemory = await acme.boss.lines(id), fromDisk = await acme.boss.on(fresh).lines(id)
    await fresh.close()
    expect(fromDisk).toEqual(inMemory)
    expect(new Set(inMemory).size).toBe(inMemory.length)
    expect(confirmed.filter((c) => !inMemory.includes(c))).toEqual([])
    expect(await revisions(id)).toEqual(numbers(inMemory.length).map((n) => n + 1))
  }, 60_000)
  it('E10 never lets two servers save the same version, and hands a file over when one is gone', async () => {
    const other = openOffice(place, { ...quiet, server: 'other' }), id = await acme.boss.note('Two servers', ['a'], acme.shared), there = acme.boss.on(other)
    expect(await add(there, id, 'b')).toMatchObject({ refused: 'moved' })
    expect(await there.lines(id)).toEqual(['a'])
    await place.database.ask("update artifact set server_until = now() - interval '1 second' where id = $1", [id])
    expect(await add(there, id, 'b')).toMatchObject({ status: 'done', revision: 2 })
    expect(await add(acme.boss, id, 'c')).toMatchObject({ refused: 'moved' })
    const free = place.database.ask.bind(undefined, 'update artifact set server_until = null where id = $1', [id]), racing = await Promise.all(numbers(40).map(async (n) => { if (n % 5 === 0) await free(); return add(n % 2 === 0 ? acme.boss : there, id, `r${n}`) }))
    const saved = racing.filter((r) => !isRefusal(r)).length
    expect(await revisions(id)).toEqual(numbers(saved + 2).map((n) => n + 1))
    expect(await acme.boss.lines(id)).toEqual(await there.lines(id))
    await other.close()
  }, 60_000)
  it('E11 opens a long history from a snapshot, the same as it was', async () => {
    const id = await acme.boss.note('Long', [0], acme.shared)
    for (const n of numbers(205)) await acme.boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: n } }])
    await office.care.run()
    expect(await place.database.ask('select revision::int as r from snapshot where artifact_id = $1 order by 1', [id])).toEqual([{ r: 0 }, { r: 200 }])
    const fresh = openOffice(place, { ...quiet, server: 'late' })
    expect(await acme.boss.on(fresh).lines(id)).toEqual(['204'])
    expect(await acme.boss.on(fresh).lines(id, { revision: 100 })).toEqual(['98'])
    await fresh.close()
  }, 60_000)
  it('E12 calculates again on a new day, also when somebody only looks', async () => {
    const id = await acme.boss.note('Days', [1], acme.shared), tomorrow = openOffice(place, { ...quiet, server: 'tomorrow', now: () => new Date(Date.now() + 86_400_000) }), agent = await agentOf(acme.boss)
    await place.database.ask('update artifact set server_until = null where id = $1', [id])
    expect(numberIn(await agent.on(tomorrow).read(id))).toBe(2)
    expect(numberIn(await agent.on(tomorrow).read(id))).toBe(2)
    expect((await acme.boss.do('fetch', { id, what: 'history' }))['changes']).toMatchObject([{ via: 'system', by: 'Agent Office' }, { revision: 1 }])
    await tomorrow.close()
  })
})
