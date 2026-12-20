import { expect, it } from 'vitest'
import { stopsAfter } from './breaking-wire.ts'
import { company, makePlace, openOffice } from './test-office.ts'

it('E06 fetches and saves a first edit inside the 60-message interruption window [cap:WORK-H4]', async () => {
  const place = await makePlace(), office = openOffice(place)
  try {
    const team = await company(office, 'acme'), id = await team.boss.note('Fresh connection', [], team.shared)
    await place.database.ask('update artifact set server_until = null where id = $1', [id])
    const wire = await stopsAfter(place.database.owner, Number.MAX_SAFE_INTEGER)
    const other = openOffice({ ...place, database: { ...place.database, owner: wire.owner } }, { server: 'other' })
    try {
      await expect.poll(() => other.rooms.isDeaf(), { timeout: 10_000 }).toBe(false)
      const who = team.boss.on(other), began = wire.sent()
      const result = await who.tryEdit(id, [{ edit: 'insertLine', after: 'start', line: { text: 'once' } }])
      const messages = wire.sent() - began
      expect(result).toMatchObject({ status: 'done', revision: 1 })
      expect(await who.lines(id)).toEqual(['once'])
      expect(await place.database.ask('select revision::int as revision from change where artifact_id = $1', [id])).toEqual([{ revision: 1 }])
      expect(messages).toBeLessThan(60)
    } finally { await other.close(); await wire.close() }
  } finally { await office.close(); await place.drop() }
}, 60_000)
