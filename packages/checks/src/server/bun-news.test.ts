import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { goesLive } from './live-person.ts'
import { leaves, company, joins, makePlace, openOffice } from './test-office.ts'

it('P03 reconnects the work listener and still closes a viewer on another server within a second [cap:WORK-H4]', async () => {
  const place = await makePlace(),
    first = openOffice(place, { server: 'first' })
  const { ask } = place.database
  const listener =
    "from pg_stat_activity where datname = current_database() and usename = 'office_work' and application_name = 'office-news' and query ilike 'listen %'"
  try {
    await expect.poll(() => first.rooms.isDeaf(), { timeout: 10_000 }).toBe(false)
    const before = await ask('select pid ' + listener)
    expect(before).toHaveLength(1)
    const { pid } = Schema.decodeUnknownSync(Schema.Struct({ pid: Schema.Int.check(Schema.isGreaterThan(0)) }))(
      before[0],
    )
    expect(await ask('select pg_terminate_backend(pid) as stopped ' + listener + ' and pid = $1', [pid])).toEqual([
      { stopped: true },
    ])
    await expect
      .poll(() => ask('select pid ' + listener + ' and pid <> $1', [pid]), { timeout: 15_000 })
      .toHaveLength(1)
    await expect.poll(() => first.rooms.isDeaf(), { timeout: 15_000 }).toBe(false)
    const second = openOffice(place, { server: 'second' })
    try {
      const team = await company(second, 'acme'),
        viewer = await joins(second, team, 'ben', 'viewer')
      const id = await team.boss.on(first).note('Quarter', ['one'], team.shared),
        live = goesLive(first, viewer, id)
      expect(await live.next('welcome')).toMatchObject({ role: 'viewer' })
      const start = performance.now()
      await leaves(second, team, 'ben')
      expect(await live.next('closed')).toEqual({ kind: 'closed', why: 'no_access' })
      expect(performance.now() - start).toBeLessThan(1_000)
    } finally {
      await second.close()
    }
    await first.close()
    await expect
      .poll(() =>
        ask("select pid from pg_stat_activity where datname = current_database() and application_name = 'office-news'"),
      )
      .toEqual([])
  } finally {
    await first.close()
    await place.drop()
  }
}, 60_000)
