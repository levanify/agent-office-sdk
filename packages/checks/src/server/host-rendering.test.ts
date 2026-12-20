import { joinedTypes, picturePainter } from '@office/server'
import { expect, it } from 'vitest'
import { given, sheetWith, textsOf } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, idIn, joins, makePlace, numberIn, openOffice } from './test-office.ts'

const fonts = new URL('../../../draw/fonts/', import.meta.url)

it('T13 T23 reports only renderers installed on this host and preserves the engines for another host [cap:WORK-K2]', async () => {
  const types = await joinedTypes(fonts), place = await makePlace()
  let office = openOffice(place, { types })
  try {
    const { port } = await office.listen({ port: 0 }), origin = 'http://127.0.0.1:' + port
    const acme = await company(office, 'acme'), auth = await agentOf(acme.boss, true)
    const http = overHttp(auth, origin).caller, mcp = overMcp(auth, origin)
    const hidden = overMcp(await agentOf(await joins(office, acme, 'hidden')), origin)
    const files = new Map<string, string>()
    for (const type of ['spreadsheet', 'document', 'deck']) {
      const id = idIn(await acme.boss.do('create', { type, title: 'Review', in: acme.shared }))
      files.set(type, id)
      const flags = { office: true, pages: false, view: false, links: true, citations: true }
      expect(await http.do('fetch', { id: type, what: 'capabilities', limit: 1 })).toMatchObject({ capabilities: flags, operations: [{ permission: 'denied' }] })
      expect(await mcp.do('fetch', { id, what: 'capabilities', limit: 1 })).toMatchObject({ capabilities: flags, revision: 0 })
      expect(await http.do('fetch', { id, what: 'edits' })).toMatchObject({ capabilities: flags })
      expect(await hidden.send('fetch', { id, what: 'view', since: 0 })).toHaveProperty('refused', 'not_found')
      expect(await mcp.send('fetch', { id, what: 'view', since: 0 })).toHaveProperty('refused', 'unsupported')
      expect(await http.send('fetch', { id, what: 'view' })).toHaveProperty('refused', 'unsupported')
      expect(await http.send('fetch', { id, what: 'picture' })).toHaveProperty('refused', 'unsupported')
      expect(await mcp.send('download', { id, format: 'pdf' })).toHaveProperty('refused', 'unsupported')
      expect(await http.tryEdit(id, [{ edit: 'rename', title: 'Changed' }])).toHaveProperty('refused', 'not_allowed')
      expect(numberIn(await mcp.do('fetch', { id, what: 'outline' }))).toBe(0)
    }
    await office.close()
    office = openOffice(place, { types, origin, painter: await picturePainter(fonts) })
    await office.listen({ port })
    for (const [type, id] of files) {
      const flags = { office: true, pages: true, view: true }
      expect(await http.do('fetch', { id: type, what: 'capabilities', limit: 1 })).toMatchObject({ capabilities: flags })
      expect(await mcp.do('fetch', { id, what: 'edits' })).toMatchObject({ capabilities: flags, revision: 0 })
      if (type === 'deck') await acme.boss.on(office).edit(id, [{ edit: 'addSlide', where: 'end', layout: 'Title Only', title: 'Review' }])
      const view = await http.do('fetch', { id, what: 'view' })
      expect(view).toHaveProperty('view.drawing')
      expect(await mcp.do('fetch', { id, what: 'view', since: numberIn(view) })).not.toHaveProperty('view')
      const picture = { id, what: 'picture' }
      if (type === 'spreadsheet') expect(await http.send('fetch', picture)).toHaveProperty('refused', 'invalid')
      const target = type === 'spreadsheet' ? { ...picture, place: 'Sheet1!A1:B3' } : picture
      expect(idIn(await http.do('fetch', target), 'picture')).toMatch(/^iVBOR/)
    }
  } finally { await office.close(); await place.drop() }
}, 120_000)

it('T23 refuses a matching view poll when the engine lacks a view even with a painter [cap:WORK-K2]', async () => {
  const painter = await picturePainter(fonts), place = await makePlace(), office = openOffice(place, { painter })
  try {
    const { boss } = await company(office, 'acme'), id = await boss.note('Notes', ['Line'])
    const look = await boss.do('fetch', { id, what: 'capabilities' })
    expect(look).toMatchObject({ capabilities: { view: false, pages: true } })
    expect(await boss.send('fetch', { id, what: 'view' })).toHaveProperty('refused', 'unsupported')
    expect(await boss.send('fetch', { id, what: 'view', since: numberIn(look), place: 'L1' })).toHaveProperty('refused', 'unsupported')
  } finally { await office.close(); await place.drop() }
}, 120_000)

it('T13 L01 rolls back the entire document batch when its workbook provider is unavailable [cap:WORK-K2]', async () => {
  const types = await joinedTypes(fonts), place = await makePlace()
  let office = openOffice(place, { types })
  try {
    const { port } = await office.listen({ port: 0 }), origin = 'http://127.0.0.1:' + port
    const { boss, shared } = await company(office, 'acme'), auth = await agentOf(boss)
    const http = overHttp(auth, origin).caller, mcp = overMcp(auth, origin)
    const artifact = await sheetWith(boss, 'Figures', [[36]], shared)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Notes', in: shared }))
    const edits = [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Figures' }] },
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: [{ text: 'Total ' }, { linked: { artifact, address: 'Sheet1!A1' } }] }] },
    ]
    const before = await textsOf(boss, id)
    await office.close()
    office = openOffice(place, { origin, types: types.filter((type) => type.name === 'document') })
    await office.listen({ port })
    expect(await http.tryEdit(id, edits)).toHaveProperty('refused', 'unsupported')
    expect(await textsOf(mcp, id)).toEqual(before)
    expect(numberIn(await http.read(id))).toBe(0)
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const change = await mcp.edit(id, edits)
    expect(await textsOf(http, id)).toContain('Total 36')
    expect((await given(http, id)).length).toBeGreaterThan(0)
    await http.do('undo', { of: [idIn(change, 'change')] })
    expect(await textsOf(mcp, id)).toEqual(before)
  } finally { await office.close(); await place.drop() }
}, 120_000)
