import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, listIn, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D04 A07 cuts a hole, inserts and moves vertices in Format with matching HTTP and MCP output [cap:SL-27] [cap:SL-27-EXT] [cap:CMD-DECK-SET-SHAPE-PATH]', async () => {
  const announced = {
    'edit deck addSlide': '2026-12-22',
    'edit deck addShape': '2026-12-22',
    'edit deck setShapePath': '2026-12-22',
  }
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const acme = await site.found(),
      boss = acme.boss,
      agent = await agentOf(boss)
    const http = overHttp(agent, site.address).caller,
      mcp = overMcp(agent, site.address)
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reader', 'viewer')), site.address)
    const stranger = overHttp(await agentOf((await company(site.office, 'foreign')).boss), site.address).caller
    const id = idIn(await http.do('create', { type: 'deck', title: 'Window', in: acme.shared }))

    const rectangle = { edit: 'addShape', kind: 'rect', slide: 'Slide 1' }
    const place = 'Slide 1/Border'
    await http.edit(id, [
      { edit: 'addSlide', where: 'end', layout: 'Blank' },
      { ...rectangle, name: 'Border', position: { x: 40, y: 20, width: 440, height: 300 } },
      { ...rectangle, name: 'Opening', position: { x: 90, y: 110, width: 180, height: 90 } },
    ])
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + encodeURIComponent(place))
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click({ timeout: 12000 })
    await button('Flip across').waitFor({ timeout: 8000 })
    const subtract = button('Subtract')
    expect(await subtract.count()).toBe(1)
    const read = { id, what: 'object', place }
    const shapePath = Schema.Struct({
      contours: Schema.Array(
        Schema.Struct({
          hole: Schema.Boolean,
          vertices: Schema.Array(Schema.Struct({ x: Schema.Finite, y: Schema.Finite })),
        }),
      ),
    })
    const see = async () => listIn(await mcp.do('fetch', read), 'objects', Schema.Struct({ shapePath }))[0]?.shapePath
    await page.getByLabel(/^Other shape/).selectOption({ label: 'Opening' })
    await subtract.click()
    await until(async () => (await see())?.contours.length, 2, 10)
    const paths = await see()
    expect(paths?.contours.map((c) => c.hole)).toEqual([false, true])
    await button('Insert vertex').click()
    await until(async () => (await see())?.contours[0]?.vertices.length, 5, 10)
    const entry = page.getByLabel(/^Vertex X/)
    await entry.fill('230')
    await entry.press('Enter')
    await until(async () => (await see())?.contours[0]?.vertices[1]?.x, 230, 10)
    const action = {
      edit: 'setShapePath',
      operation: 'move',
      shape: place,
      contour: 0,
      vertex: 1,
      point: { x: 240, y: 15 },
    }
    for (const client of [http, mcp]) {
      const detail = await client.do('fetch', { id, what: 'capabilities', place: action.edit })
      expect(detail).toMatchObject({ operations: [{ name: action.edit, permission: 'allowed' }] })
      for (const op of ['create', 'union', 'subtract', 'intersect', 'combine', 'fragment', 'move', 'insert', 'remove'])
        expect(JSON.stringify(detail)).toContain(op)
      expect(await client.do('fetch', { ...read, what: 'content' })).toMatchObject({
        text: [{ shapePath: await see() }],
      })
    }
    expect(await viewer.tryEdit(id, [action])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', read)).toHaveProperty('refused', 'not_found')
    expect(await http.tryEdit(id, [{ ...action, vertex: 80 }])).toHaveProperty('refused', 'invalid')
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

    expect(edited?.contours[0]?.vertices[1]).toEqual(action.point)
    const copy = await importCopy(boss, id, 'pptx', await given(http, id), acme.shared)
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect((await see())?.contours[0]?.vertices[1]?.x).toBe(230)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await see()).toEqual(edited)
    await page.getByLabel(/^Vertex number/).selectOption('1')
    await button('Remove vertex').click()
    await until(async () => (await see())?.contours[0]?.vertices.length, 4, 10)
    expect(await see()).toEqual(paths)
    expect(await mcp.do('fetch', { ...read, id: copy })).toMatchObject({ objects: [{ shapePath: edited }] })
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
