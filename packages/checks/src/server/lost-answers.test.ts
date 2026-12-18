import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { losesTheAnswerTo, type BreakingWire } from './breaking-wire.ts'
import { company, idIn, makePlace, openOffice, type Company, type Place } from './test-office.ts'

describe('answers of the database that get lost', () => {
  let place: Place, office: Office, acme: Company, wire: BreakingWire
  beforeAll(async () => {
    place = await makePlace()
    wire = await losesTheAnswerTo(place.database.owner, 'update upload set arrived_at')
    const through = { ...place, database: { ...place.database, owner: wire.owner } }, first = openOffice(through), { port } = await first.listen({ port: 0 })
    await first.close()
    office = openOffice(through, { origin: `http://127.0.0.1:${port}`, report: () => undefined })
    await office.listen({ port })
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => { await office.close(); await wire.close(); await place.drop() })

  it('T21 keeps an uploaded file that arrived, when nobody heard that it was saved', async () => {
    const bytes = new TextEncoder().encode('one\ntwo'), call = { name: 'kept.notes', size: bytes.length, changeId: acme.boss.changeId() }, announced = await acme.boss.do('upload', call)
    const answer = await fetch(idIn(announced, 'url'), { method: 'PUT', body: bytes, headers: { 'content-type': 'application/octet-stream' } })
    expect([answer.status >= 400, wire.breaks()]).toEqual([true, 1])
    expect(await acme.boss.do('upload', call)).toMatchObject({ arrived: true })
    expect(await acme.boss.lines(idIn(await acme.boss.do('create', { type: 'document', title: 'Kept', from: idIn(announced, 'uploadId'), in: acme.shared })))).toEqual(['one', 'two'])
  })
})
