import { expect, it } from 'vitest'
import { company, good, makePlace, openOffice } from './test-office.ts'

it('V05 uses one physical app session for sequential calls and respects the session share under load [cap:WORK-H4]', async () => {
  const place = await makePlace()
  try {
    const setup = openOffice(place)
    const key = await company(setup, 'acme').then(({ boss }) => boss.key).finally(() => setup.close())
    const sessions = () => place.database.ask("select pid from pg_stat_activity where datname = current_database() and usename = 'office_app' order by pid")
    await expect.poll(sessions).toEqual([])
    const office = openOffice(place, { database: { owner: place.database.owner, password: place.database.password, connections: 12 } })
    try {
      const read = async () => good(await office.settings.me(key)).person.id
      const member = await read(), first = await sessions()
      expect(first).toHaveLength(1)
      expect(await read()).toBe(member)
      expect(await sessions()).toEqual(first)
      expect(await Promise.all(Array.from({ length: 24 }, read))).toEqual(Array.from({ length: 24 }, () => member))
      expect(await sessions()).toHaveLength(4)
      expect(await read()).toBe(member)
    } finally { await office.close() }
    await expect.poll(sessions).toEqual([])
  } finally { await place.drop() }
}, 60_000)
