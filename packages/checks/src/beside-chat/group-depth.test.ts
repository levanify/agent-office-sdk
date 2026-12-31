import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, listIn, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D08 A07 inspects grouped shape coordinates and replays stacking edits between the editor and two clients [cap:SL-23] [cap:SL-24] [cap:CMD-DECK-GROUP-SHAPES] [cap:CMD-DECK-ARRANGE-SHAPES]', async () => {
  const site = await Site.open({})
  try {
    const acme = await site.found(),
      boss = acme.boss,
      agent = await agentOf(boss),
      http = overHttp(agent, site.address).caller,
      mcp = overMcp(agent, site.address)
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reader', 'viewer')), site.address)
    const stranger = overHttp(await agentOf((await company(site.office, 'foreign')).boss), site.address).caller
    const id = idIn(await http.do('create', { type: 'deck', title: 'Geometry', in: acme.shared }))
    const first = 'Slide 1/First',
      second = 'Slide 1/Second',
      group = 'Slide 1/Group 4'
    const add = (name: string, x: number, width: number) => ({
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'rect',
      name,
      position: { x, y: 30, width, height: 20 },
    })
    const groupEdit = { edit: 'groupShapes', shapes: [first, second], group: true }
    await http.edit(id, [
      { edit: 'addSlide', where: 'end', layout: 'Blank' },
      add('First', 10, 30),
      add('Second', 70, 50),
      add('Third', 170, 80),
      groupEdit,
    ])
    const read = { id, what: 'object', place: group }
    const shapePlacement = Schema.Struct({
      depth: Schema.Finite,
      groups: Schema.Array(Schema.String),
      members: Schema.optional(Schema.Array(Schema.String)),
      frame: Schema.Struct({ x: Schema.Finite, flipH: Schema.Boolean }),
    })
    const inspect = async (place: string) =>
      listIn(
        await mcp.do('fetch', { ...read, place }),
        'objects',
        Schema.Struct({ id: Schema.String, shapePlacement }),
      )[0]
    const parent = await inspect(group),
      child = await inspect(first)
    if (parent === undefined || child === undefined) throw new Error('Missing placement')
    expect(parent.shapePlacement.members?.[0]).toBe(child.id)
    expect(child.shapePlacement).toMatchObject({ depth: 0, groups: [parent.id], frame: { x: 10, flipH: false } })
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + encodeURIComponent(group))
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click({ timeout: 12000 })
    await page.getByRole('button', { name: 'Flip across', exact: true }).click({ timeout: 8000 })
    await until(async () => (await inspect(first))?.shapePlacement.frame.x, 90, 10)
    await page.getByRole('button', { name: 'To the front', exact: true }).click({ timeout: 8000 })
    await until(async () => (await inspect(group))?.shapePlacement.depth, 1, 10)
    const split = { edit: 'groupShapes', group: false, shapes: [group] }
    const back = { edit: 'arrangeShapes', order: 'back', shapes: [group] }
    for (const client of [http, mcp])
      for (const action of [split, back]) {
        const detail = await client.do('fetch', { id, what: 'capabilities', place: action.edit })
        expect(detail).toMatchObject({ operations: [{ name: action.edit, permission: 'allowed' }] })
        expect(await viewer.tryEdit(id, [action])).toHaveProperty('refused', 'not_allowed')
      }
    expect(await stranger.send('fetch', read)).toHaveProperty('refused', 'not_found')
    expect(await http.tryEdit(id, [groupEdit, { ...back, order: 'unknown' }])).toHaveProperty('refused', 'invalid')
    const seen = await mcp.do('fetch', read)
    const request = {
      id,
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      baseRevision: numberIn(seen),
      changeId: mcp.changeId(),
      edits: [back, split],
    }
    const [one, replay] = await Promise.all([mcp.do('edit', request), http.do('edit', request)])
    expect(replay).toMatchObject({ change: idIn(one, 'change'), revision: numberIn(seen) + 1 })
    expect((await inspect(first))?.shapePlacement).toMatchObject({
      groups: [],
      depth: 0,
      frame: { x: 90, flipH: true },
    })
    const copy = await importCopy(boss, id, 'pptx', await given(http, id), acme.shared)
    expect(await mcp.do('fetch', { ...read, id: copy, place: first })).toMatchObject({
      objects: [{ shapePlacement: { groups: [], depth: 0, frame: { x: 90, flipH: true } } }],
    })
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect((await inspect(first))?.shapePlacement.groups).toEqual([parent.id])
    expect((await inspect(group))?.shapePlacement.depth).toBe(1)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect((await inspect(first))?.shapePlacement.groups).toEqual([])
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
