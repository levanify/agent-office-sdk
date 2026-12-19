import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { isRefusal, refuse } from '@office/core'
import type { Office } from '@office/server'
import { stopsAfter } from './breaking-wire.ts'
import { company, idIn, makePlace, numberIn, openOffice, type Company, type Place } from './test-office.ts'

const quiet = { report: () => undefined }
describe('a server that stops while it saves one edit', () => {
  let place: Place, office: Office, acme: Company
  beforeAll(async () => { place = await makePlace(); office = openOffice(place, quiet); acme = await company(office, 'acme') }, 600_000)
  afterAll(async () => { await office.close(); await place.drop() })
  const letGo = (id: string) => place.database.ask('update artifact set server_until = null where id = $1', [id])
  const revisions = async (id: string): Promise<readonly number[]> => (await place.database.ask("select revision::int as r from change where artifact_id = $1 and branch = 'main' order by revision", [id])).map((r) => Number(r['r']))

  it.each(['is cut', 'goes, and nothing comes back'] as const)('E06 E13 loses nothing confirmed and saves nothing twice, whichever message to the database was the last one and %s', async (last) => {
    const stood = new Set<string>()
    let steps = 0
    for (let whole = false; !whole; steps++) {
      const id = await acme.boss.note(`Stopped ${steps}`, ['before'], acme.shared), look = await acme.boss.read(id), wire = await stopsAfter(place.database.owner, steps, last), input = { id, changeId: acme.boss.changeId(), request: idIn(look, 'request'), seen: [idIn(look, 'seen')], baseRevision: numberIn(look), edits: [{ edit: 'insertLine', after: 'start', line: { text: 'saved' } }] }
      const stops = openOffice({ ...place, database: { ...place.database, owner: wire.owner } }, { ...quiet, server: `stops ${last} ${steps}` })
      await letGo(id)
      const first = await acme.boss.on(stops).send('edit', input).catch((error: unknown) => refuse('again', String(error)))
      whole = wire.breaks() === 0
      wire.mend()
      await stops.close()
      await wire.close()
      await letGo(id)
      const next = openOffice(place, { ...quiet, server: `next ${last} ${steps}` }), boss = acme.boss.on(next), left = await boss.lines(id), says = `${last} after ${steps} messages`
      stood.add(left.join(' '))
      if (!isRefusal(first)) expect(left, says).toEqual(['saved', 'before'])
      const again = await boss.send('edit', input)
      expect(again, says).toMatchObject({ status: 'done', revision: 2, ...(isRefusal(first) ? {} : { change: first['change'] }) })
      expect([await boss.lines(id), await revisions(id)], says).toEqual([['saved', 'before'], [1, 2]])
      await next.close()
    }
    expect([...stood].sort()).toEqual(['before', 'saved before'])
    expect(steps).toBeGreaterThan(8)
  }, 600_000)
})
