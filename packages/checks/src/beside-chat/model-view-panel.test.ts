import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, listIn, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D10 A07 previews a 3D mesh in Format and reopens an independently rotated agent view through a PPTX copy [cap:SL-28] [cap:CMD-DECK-SET-MODEL-VIEW]', async () => {
  const site = await Site.open({
    announced: { announced: { 'edit deck addSlide': '2026-12-22', 'edit deck setModelView': '2026-12-22' }, able: {} },
  })
  try {
    const acme = await site.found(),
      boss = acme.boss,
      agent = await agentOf(boss)
    const http = overHttp(agent, site.address).caller,
      mcp = overMcp(agent, site.address)
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reader', 'viewer')), site.address)
    const stranger = overHttp(await agentOf((await company(site.office, 'foreign')).boss), site.address).caller
    const id = idIn(await http.do('create', { type: 'deck', title: 'Model review', in: acme.shared }))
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

    const insert = button('Insert 3D model')
    expect(await insert.count()).toBe(1)
    const mesh = page.getByLabel('Mesh JSON', { exact: true })
    const vertex = (x: number, y: number, z: number) => ({ x, y, z })
    const asset = {
      vertices: [vertex(0, 1, 1), vertex(0, -1, 1), vertex(-1, 0, -1)],
      triangles: [{ a: 0, b: 1, c: 2 }],
      colour: '#DD9977',
    }
    await mesh.fill(JSON.stringify(asset))
    await insert.click()
    const place = 'Slide 1/Model 1'
    const read = { id, what: 'object', place }
    const model3d = Schema.Struct({
      format: Schema.String,
      fallback: Schema.String,
      asset: Schema.Unknown,
      rotation: Schema.Struct({ x: Schema.Finite, y: Schema.Finite, z: Schema.Finite }),
      camera: Schema.Struct({ distance: Schema.Finite, fieldOfView: Schema.Finite }),
    })
    const see = async () => listIn(await mcp.do('fetch', read), 'objects', Schema.Struct({ model3d }))[0]?.model3d
    const field = async (label: RegExp, value: number) => {
      const entry = page.getByLabel(label)
      await entry.fill(String(value))
      await entry.press('Enter')
    }
    await field(/^Rotate Y/, 35)
    await until(async () => (await see())?.rotation.y, 35, 10)
    await field(/^Camera distance/, 8)
    await until(async () => (await see())?.camera.distance, 8, 10)
    await field(/^Field of view/, 60)
    await until(async () => (await see())?.camera.fieldOfView, 60, 10)
    const initial = await see()
    expect(initial).toMatchObject({ asset, format: 'glb', fallback: 'png' })
    const action = { edit: 'setModelView', action: 'view', model: place, rotation: vertex(30, 20, 10) }
    for (const client of [http, mcp]) {
      const detail = await client.do('fetch', { id, what: 'capabilities', place: action.edit })
      expect(detail).toMatchObject({ operations: [{ name: action.edit, permission: 'allowed' }] })
      for (const op of ['create', 'view', 'rotation', 'camera', 'triangles'])
        expect(JSON.stringify(detail)).toContain(op)
      expect(await client.do('fetch', { ...read, what: 'content' })).toMatchObject({ text: [{ model3d: initial }] })
    }
    expect(await viewer.tryEdit(id, [action])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', read)).toHaveProperty('refused', 'not_found')
    expect(await http.tryEdit(id, [{ ...action, rotation: vertex(0, 361, 0) }])).toHaveProperty('refused', 'invalid')
    expect(await see()).toEqual(initial)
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
    expect(edited).toEqual({ ...initial, rotation: action.rotation })
    const copy = await importCopy(boss, id, 'pptx', await given(http, id), acme.shared)
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect(await see()).toEqual(initial)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await see()).toEqual(edited)
    expect(await mcp.do('fetch', { ...read, id: copy })).toMatchObject({ objects: [{ model3d: edited }] })
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
