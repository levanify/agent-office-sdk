import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, listIn, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D08 A07 creates and reorganizes an announced hierarchy in Format before agent changes and PowerPoint reimport [cap:SL-26] [cap:CMD-DECK-SET-DIAGRAM]', async () => {
  const site = await Site.open({
    announced: { announced: { 'edit deck addSlide': '2026-12-22', 'edit deck setDiagram': '2026-12-22' }, able: {} },
  })
  try {
    const acme = await site.found(),
      boss = acme.boss,
      agent = await agentOf(boss)
    const http = overHttp(agent, site.address).caller,
      mcp = overMcp(agent, site.address)
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reader', 'viewer')), site.address)
    const stranger = overHttp(await agentOf((await company(site.office, 'foreign')).boss), site.address).caller
    const id = idIn(await http.do('create', { type: 'deck', title: 'Hiring plan', in: acme.shared }))
    await http.edit(id, [{ edit: 'addSlide', where: 'end', layout: 'Blank' }])
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=Slide%201')
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click({ timeout: 12000 })
    await page
      .getByLabel(/^Layout/)
      .first()
      .waitFor({ timeout: 8000 })
    const insert = button('Insert hierarchy')
    expect(await insert.count()).toBe(1)
    await insert.click()
    const label = page.getByLabel('Item 2 label', { exact: true })
    await label.fill('Advisory')
    await label.press('Enter')
    const place = 'Slide 1/Diagram 1'
    const read = { id, what: 'object', place }
    const diagram = Schema.Struct({
      layout: Schema.String,
      nodes: Schema.Array(
        Schema.Struct({ id: Schema.Finite, parent: Schema.NullOr(Schema.Finite), text: Schema.String }),
      ),
    })
    const see = async () => listIn(await mcp.do('fetch', read), 'objects', Schema.Struct({ diagram }))[0]?.diagram
    const node = async (id: number) => (await see())?.nodes.find((n) => n.id === id)
    await until(async () => (await node(2))?.text, 'Advisory', 10)
    await button('Demote item 3').click()
    await until(async () => (await node(3))?.parent, 2, 10)
    await button('Promote item 3').click()
    await until(async () => (await node(3))?.parent, 1, 10)
    await button('Move item 3 up').click()
    await until(async () => (await see())?.nodes[1]?.id, 3, 10)
    await button('Add child to item 2').click()
    await until(async () => (await node(4))?.parent, 2, 10)
    await page.getByLabel('Item 4 parent', { exact: true }).selectOption('3')
    await until(async () => (await node(4))?.parent, 3, 10)
    await page.getByLabel(/^Hierarchy direction/).selectOption('right')
    await until(async () => (await see())?.layout, 'right', 10)
    const action = { edit: 'setDiagram', diagram: place, action: 'rename', id: 4, text: 'Research' }
    for (const client of [http, mcp]) {
      const detail = await client.do('fetch', { id, what: 'capabilities', place: action.edit })
      expect(detail).toMatchObject({ operations: [{ name: action.edit, permission: 'allowed' }] })
      for (const op of ['create', 'add', 'remove', 'promote', 'demote', 'move', 'layout', 'rename'])
        expect(JSON.stringify(detail)).toContain(op)
      expect(await client.do('fetch', { ...read, what: 'content' })).toMatchObject({ text: [{ diagram: await see() }] })
    }
    expect(await viewer.tryEdit(id, [action])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', read)).toHaveProperty('refused', 'not_found')
    expect(
      await http.tryEdit(id, [{ edit: 'setDiagram', diagram: place, action: 'move', id: 1, parent: 4, index: 0 }]),
    ).toHaveProperty('refused', 'invalid')
    const seen = await mcp.do('fetch', read)
    const request = {
      id,
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      baseRevision: numberIn(seen),
      changeId: mcp.changeId(),
      edits: [action],
    }
    const [one, replay] = await Promise.all([mcp.do('edit', request), http.do('edit', request)])
    expect(replay).toMatchObject({ change: idIn(one, 'change'), revision: numberIn(seen) + 1 })
    const edited = await see()
    expect(edited?.nodes[2]).toEqual({ id: 4, parent: 3, text: 'Research' })
    const copy = await importCopy(boss, id, 'pptx', await given(http, id), acme.shared)
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect((await node(4))?.text).not.toBe('Research')
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await see()).toEqual(edited)
    await button('Remove item 3').click()
    await until(async () => (await see())?.nodes.length, 2, 10)
    expect(await mcp.do('fetch', { ...read, id: copy })).toMatchObject({ objects: [{ diagram: edited }] })
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
