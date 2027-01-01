import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, listIn, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D08 A07 edits gradient stops and line dashes in Format and resolves theme colours across agents [cap:SL-25] [cap:CMD-DECK-SET-SHAPE-STYLE]', async () => {
  const site = await Site.open({})
  try {
    const acme = await site.found(),
      boss = acme.boss,
      agent = await agentOf(boss),
      http = overHttp(agent, site.address).caller,
      mcp = overMcp(agent, site.address)
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reader', 'viewer')), site.address)
    const stranger = overHttp(await agentOf((await company(site.office, 'foreign')).boss), site.address).caller
    const id = idIn(await http.do('create', { type: 'deck', title: 'Paint', in: acme.shared }))
    const place = 'Slide 1/Badge'
    await http.edit(id, [
      { edit: 'addSlide', where: 'end', layout: 'Blank' },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'rect',
        name: 'Badge',
        position: { x: 50, y: 40, width: 120, height: 60 },
        look: { fill: '#214060', line: { colour: '#228844', width: 2, dash: 'dashed' } },
      },
    ])
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + encodeURIComponent(place))
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click({ timeout: 12000 })
    await page.getByRole('button', { name: 'Flip across', exact: true }).waitFor({ timeout: 8000 })
    const start = page.getByRole('button', { name: 'Use linear gradient', exact: true })
    expect(await start.count()).toBe(1)
    const read = { id, what: 'object', place }
    const stop = Schema.Struct({ colour: Schema.String, opacity: Schema.Finite, at: Schema.Finite })
    const shapePaint = Schema.Struct({
      fill: Schema.Struct({ angle: Schema.optional(Schema.Finite), stops: Schema.optional(Schema.Array(stop)) }),
      line: Schema.Struct({ dash: Schema.String }),
    })
    const see = async () => listIn(await mcp.do('fetch', read), 'objects', Schema.Struct({ shapePaint }))[0]?.shapePaint
    await start.click()
    const count = async () => (await see())?.fill.stops?.length
    await until(count, 2, 10)
    await page.getByRole('button', { name: 'Add colour stop', exact: true }).click()
    await until(count, 3, 10)
    const move = page.getByLabel(/^Stop 2 position/)
    await move.fill('25')
    await move.press('Enter')
    await until(async () => (await see())?.fill.stops?.[1]?.at, 0.25, 10)
    const angle = page.getByLabel(/^Gradient angle/)
    await angle.fill('75')
    await angle.press('Enter')
    await until(async () => (await see())?.fill.angle, 75, 10)
    await page.getByLabel(/^Line style/).selectOption('dashDot')
    await until(async () => (await see())?.line.dash, 'dashDot', 10)
    const action = {
      edit: 'setShapeStyle',
      shapes: [place],
      look: { gradientEdit: { action: 'colour', index: 1, colour: { fixed: '#DD4488', opacity: 0.6 } } },
    }
    for (const client of [http, mcp]) {
      const detail = await client.do('fetch', { id, what: 'capabilities', place: action.edit })
      expect(detail).toMatchObject({ operations: [{ name: action.edit, permission: 'allowed' }] })
      expect(JSON.stringify(detail)).toContain('gradientEdit')
    }
    expect(await viewer.tryEdit(id, [action])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', read)).toHaveProperty('refused', 'not_found')
    expect(
      await http.tryEdit(id, [{ ...action, look: { gradientEdit: { action: 'remove', index: 22 } } }]),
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
    expect(edited?.fill.stops?.[1]).toEqual({ at: 0.25, colour: '#DD4488', opacity: 0.6 })
    const copy = await importCopy(boss, id, 'pptx', await given(http, id), acme.shared)
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect((await see())?.fill.stops?.[1]?.colour).not.toBe('#DD4488')
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await see()).toEqual(edited)
    await page.getByRole('button', { name: 'Remove stop 2', exact: true }).click()
    await until(count, 2, 10)
    expect(await mcp.do('fetch', { ...read, id: copy })).toMatchObject({ objects: [{ shapePaint: edited }] })
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
