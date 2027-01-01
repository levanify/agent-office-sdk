import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, listIn, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D08 A07 edits both line connections in the panel and replays authorized changes between agents [cap:SL-22] [cap:CMD-DECK-SET-POSITION] [cap:CMD-DECK-ADD-SHAPE]', async () => {
  const site = await Site.open({})
  try {
    const acme = await site.found(),
      boss = acme.boss,
      agent = await agentOf(boss),
      http = overHttp(agent, site.address).caller,
      mcp = overMcp(agent, site.address)
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reader', 'viewer')), site.address)
    const stranger = overHttp(await agentOf((await company(site.office, 'foreign')).boss), site.address).caller
    const id = idIn(await http.do('create', { type: 'deck', title: 'Flow', in: acme.shared }))
    const shape = {
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'rect',
      name: 'Start',
      position: { x: 20, y: 30, width: 80, height: 40 },
    }
    const arrow = 'Slide 1/Route'
    const firstShape = 'Slide 1/Start'
    const lastShape = 'Slide 1/Finish'
    const startPort = { target: firstShape, site: 3 }
    await http.edit(id, [
      { edit: 'addSlide', where: 'end', layout: 'Blank' },
      shape,
      { ...shape, name: 'Finish', position: { ...shape.position, x: 300, y: 90 } },
      { ...shape, kind: 'straightConnector1', name: 'Route', connectorPorts: { start: startPort } },
    ])
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + encodeURIComponent(arrow))
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click({ timeout: 12000 })
    await page.getByRole('button', { name: 'Flip across', exact: true }).waitFor({ timeout: 8000 })
    const start = page.getByLabel('Start connection', { exact: true })
    const end = page.getByLabel('End connection', { exact: true })
    expect(await start.count()).toBe(1)
    const read = { id, what: 'object', place: arrow }
    const target = await http.do('fetch', { ...read, place: lastShape })
    expect(target).toMatchObject({
      objects: [
        {
          connectionSites: [
            { index: 0, x: 340, y: 90 },
            { index: 1, x: 300, y: 110 },
            { index: 2, x: 340, y: 130 },
            { index: 3, x: 380, y: 110 },
          ],
        },
      ],
    })
    const targetId = listIn(target, 'objects', Schema.Struct({ id: Schema.String }))[0]?.id
    if (targetId === undefined) throw new Error('Missing connector target')
    const endPoint = Schema.Struct({
      x: Schema.Finite,
      y: Schema.Finite,
      site: Schema.optional(Schema.Finite),
      target: Schema.optional(Schema.String),
    })
    const connector = Schema.Struct({ start: endPoint, end: endPoint })
    const see = async () => listIn(await mcp.do('fetch', read), 'objects', Schema.Struct({ connector }))[0]?.connector
    expect(await start.locator('option:checked').innerText()).toBe('Start · site 3 (100, 50)')
    await end.selectOption({ label: 'Finish · site 1 (300, 110)' })
    await until(async () => (await see())?.end.target, targetId, 10)
    expect(await see()).toMatchObject({
      start: { x: 100, y: 50, site: 3 },
      end: { x: 300, y: 110, site: 1, target: targetId },
    })
    await start.selectOption({ label: 'Unattached' })
    await until(async () => (await see())?.start.site, undefined, 10)
    for (const client of [http, mcp])
      for (const name of ['addShape', 'setPosition']) {
        const detail = await client.do('fetch', { id, what: 'capabilities', place: name })
        expect(detail).toMatchObject({ operations: [{ name, permission: 'allowed' }] })
        expect(JSON.stringify(detail)).toContain('connectorPorts')
      }
    const action = { edit: 'setPosition', shapes: [arrow], connectorPorts: { start: startPort } }
    expect(await viewer.tryEdit(id, [action])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', read)).toHaveProperty('refused', 'not_found')
    expect(
      await http.tryEdit(id, [{ ...action, connectorPorts: { start: { ...startPort, site: 80 } } }]),
    ).toHaveProperty('refused', 'invalid')
    const seen = await http.do('fetch', read)
    const request = {
      id,
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      baseRevision: numberIn(seen),
      changeId: mcp.changeId(),
      edits: [action],
    }
    const [first, replay] = await Promise.all([mcp.do('edit', request), http.do('edit', request)])
    expect(replay).toMatchObject({ change: idIn(first, 'change'), revision: numberIn(seen) + 1 })
    await until(async () => (await see())?.start.site, 3, 10)
    const copy = await importCopy(boss, id, 'pptx', await given(http, id), acme.shared)
    const undo = await http.do('undo', { of: [idIn(first, 'change')] })
    await until(async () => (await see())?.start.site, undefined, 10)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    await until(async () => (await see())?.start.site, 3, 10)
    const prior = await mcp.do('fetch', read)
    await http.edit(id, [{ edit: 'setPosition', shapes: [firstShape], moveY: 22 }])
    await until(async () => (await see())?.start.y, 72, 10)
    expect(
      await mcp.send('edit', {
        ...request,
        request: idIn(prior, 'request'),
        seen: [idIn(prior, 'seen')],
        baseRevision: numberIn(prior),
        changeId: mcp.changeId(),
        edits: [{ ...action, connectorPorts: { start: null } }],
      }),
    ).toHaveProperty('refused', 'changed_since')
    expect(await http.do('fetch', { ...read, id: copy })).toMatchObject({
      objects: [{ connector: { start: { x: 100, y: 50, site: 3 }, end: { x: 300, y: 110, site: 1 } } }],
    })
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
