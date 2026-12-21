import { joinedTypes } from '@office/server'
import { expect, it } from 'vitest'
import { cellsIn, given, importCopy, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, idIn, joins, makePlace, numberIn, openOffice, type Caller } from './test-office.ts'

const fonts = new URL('../../../draw/fonts/', import.meta.url)

async function proposal(who: Caller, id: string, value: number) {
  const at = 'Sheet1!A1', read = await who.read(id, { place: at })
  return {
    id, baseRevision: numberIn(read), request: idIn(read, 'request'), seen: [idIn(read, 'seen')], changeId: who.changeId(),
    edits: [{ edit: 'setCells', at, values: [[value]] }],
  }
}

it('T13 T06 T21 protects a stored workbook during a provider outage and replays its committed edit once [cap:WORK-K2]', async () => {
  const types = await joinedTypes(fonts), place = await makePlace()
  let office = openOffice(place, { types })
  try {
    const { port } = await office.listen({ port: 0 }), origin = 'http://127.0.0.1:' + port
    const acme = await company(office, 'acme'), agent = await agentOf(acme.boss), read = await agentOf(acme.boss, true)
    const outsider = await agentOf((await company(office, 'other')).boss), hidden = await agentOf(await joins(office, acme, 'hidden'))
    const id = await sheetWith(acme.boss, 'Forecast', [[19]], acme.shared)
    const sent = await proposal(agent, id, 23), committed = await agent.do('edit', sent), change = idIn(committed, 'change')
    const pending = await proposal(agent, id, 41), revision = numberIn(committed)
    await office.close()
    office = openOffice(place, { origin, types: types.filter((type) => type.name === 'document') })
    await office.listen({ port })
    const http = overHttp(agent, origin).caller, mcp = overMcp(agent, origin)
    for (const user of [outsider, hidden]) {
      expect(await overMcp(user, origin).send('fetch', { id, what: 'capabilities' })).toHaveProperty('refused', 'not_found')
      expect(await overHttp(user, origin).caller.send('open', { id })).toHaveProperty('refused', 'not_found')
    }
    for (const client of [http, mcp]) {
      for (const what of ['content', 'capabilities']) {
        const result = await client.send('fetch', { id, what })
        expect(result).toHaveProperty('refused', 'unsupported')
        expect(JSON.stringify(result)).not.toContain('Forecast')
        expect(result).not.toHaveProperty('seen')
      }
      expect(await client.send('open', { id })).toHaveProperty('refused', 'unsupported')
      expect(await client.send('download', { id, format: 'office' })).toHaveProperty('refused', 'unsupported')
      expect(await client.send('edit', pending)).toHaveProperty('refused', 'unsupported')
      expect(await client.send('edit', sent)).toMatchObject({ status: 'done', change })
    }
    expect(await overHttp(read, origin).caller.send('edit', pending)).toHaveProperty('refused', 'not_allowed')
    const doc = idIn(await http.do('create', { type: 'document', title: 'Notes', in: acme.shared }))
    expect(await mcp.do('fetch', { id: doc, what: 'outline' })).toMatchObject({ revision: 0, type: 'document' })
    await office.close()
    office = openOffice(place, { types, origin })
    await office.listen({ port })
    const restored = agent.on(office)
    expect(numberIn(await restored.read(id))).toBe(revision)
    expect(await cellsIn(http, id, 'Sheet1!A1')).toEqual([[23]])
    const copy = await importCopy(restored, id, 'xlsx', await given(mcp, id), acme.shared)
    expect(await cellsIn(http, copy, 'Sheet1!A1')).toEqual([[23]])
    const undo = await mcp.do('undo', { of: [change] })
    expect(await cellsIn(http, id, 'Sheet1!A1')).toEqual([[19]])
    await http.do('undo', { of: [idIn(undo, 'change')] })
    expect(await cellsIn(mcp, id, 'Sheet1!A1')).toEqual([[23]])
    expect(numberIn(await restored.read(id))).toBe(revision + 2)
  } finally { await office.close(); await place.drop() }
}, 120_000)
