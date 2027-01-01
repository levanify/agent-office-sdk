import { afterAll, beforeAll, expect, it } from 'vitest'
import { goesLive } from './live-person.ts'
import { pooler, type Pooler } from './pooler.ts'
import {
  company,
  idIn,
  joins,
  leaves,
  makePlace,
  startAt,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

let place: Place, between: Pooler
beforeAll(async () => {
  place = await makePlace()
  between = await pooler(place.database.owner)
}, 60_000)
afterAll(async () => {
  between.stop()
  await place.drop()
})
const starts = async () => {
  const { owner, password } = place.database
  return (
    await startAt(place, {
      database: { owner, password, pooler: between.address(owner) },
      address: 'http://localhost:4100',
      port: 0,
      tell: () => undefined,
    })
  ).office
}

const sheetWith = async ({ boss, shared }: Company, amount: number): Promise<string> => {
  const id = idIn(await boss.do('create', { type: 'spreadsheet', title: `Sheet ${amount}`, in: shared }))
  await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[amount]] }])
  return id
}
const cellIn = async (who: Caller, id: string): Promise<string> =>
  JSON.stringify(await who.read(id, { place: 'Sheet1!A1:A1' }))

it('V02 works through a pooler that moves transactions between connections, and listens beside it [cap:WORK-H1]', async () => {
  const [first, second] = [await starts(), await starts()]
  try {
    const acme = await company(first, 'acme'),
      ben = await joins(first, acme, 'ben', 'viewer'),
      ids = await Promise.all(Array.from({ length: 12 }, (_, at) => sheetWith(acme, 7_000 + at)))
    for (const [at, id] of ids.entries()) expect(await cellIn(ben.on(second), id)).toContain(String(7_000 + at))
    await expect.poll(() => second.rooms.isDeaf(), { timeout: 10_000 }).toBe(false)
    const live = goesLive(second, ben, await sheetWith({ ...acme, boss: acme.boss.on(second) }, 1))
    expect(await live.next('welcome')).toMatchObject({ role: 'viewer' })
    await leaves(first, acme, 'ben')
    expect(await live.next('closed')).toEqual({ kind: 'closed', why: 'no_access' })
    expect(between.wrong()).toEqual([])
    expect(between.users()).toEqual(['office_app', 'office_door', 'office_work'])
    expect(between.swaps()).toBeGreaterThan(0)
  } finally {
    await Promise.all([first.close(), second.close()])
  }
}, 120_000)

it('V11 opens no more connections than it was told, also with five and with many who ask at once', async () => {
  const own = await makePlace(),
    { owner, password, ask } = own.database,
    { office } = await startAt(own, {
      database: { owner, password, mostConnections: 5 },
      address: 'http://localhost:4100',
      port: 0,
      tell: () => undefined,
    }),
    most: number[] = [],
    counting = new AbortController(),
    counts = async (): Promise<void> => {
      const rows = await ask(
        "select pid from pg_stat_activity where datname = current_database() and application_name in ('office-app', 'office-door', 'office-work', 'office-news')",
      )
      most.push(rows.length)
      if (!counting.signal.aborted) await counts()
    },
    counted = counts()
  try {
    const acme = await company(office, 'five'),
      ben = await joins(office, acme, 'ben', 'editor'),
      ids = await Promise.all(
        Array.from({ length: 20 }, (_, at) => sheetWith(at % 2 === 0 ? acme : { ...acme, boss: ben }, 7_000 + at)),
      )
    for (const [at, id] of ids.entries()) expect(await cellIn(acme.boss, id)).toContain(String(7_000 + at))
    await expect.poll(() => Math.max(...most), { timeout: 20_000 }).toBe(5)
    await expect(
      startAt(own, { database: { owner, password, mostConnections: 4 }, address: 'http://localhost:4100', port: 0 }),
    ).rejects.toBeInstanceOf(RangeError)
  } finally {
    counting.abort()
    await counted
    await office.close()
    await own.drop()
  }
}, 120_000)
