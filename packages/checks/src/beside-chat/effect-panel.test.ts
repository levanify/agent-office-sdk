import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, importCopy, sent } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, listIn, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D10 A07 edits picture glow, filter and reflection in the panel and replays an authorized change between agents [cap:SL-21] [cap:SL-21-EXT] [cap:CMD-DECK-SET-SHAPE-STYLE]', async () => {
  const site = await Site.open({})
  try {
    const acme = await site.found(),
      boss = acme.boss,
      agent = await agentOf(boss),
      http = overHttp(agent, site.address).caller,
      mcp = overMcp(agent, site.address)
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reader', 'viewer')), site.address)
    const stranger = overHttp(await agentOf((await company(site.office, 'foreign')).boss), site.address).caller
    const id = idIn(await http.do('create', { type: 'deck', title: 'Styles', in: acme.shared }))
    const picture = 'Slide 1/Logo',
      upload = await sent(
        http,
        'red.png',
        Buffer.from(
          'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR42mP4z8AARwzIHABvqgf5aN2vpwAAAABJRU5ErkJggg==',
          'base64',
        ),
      )
    await http.edit(id, [
      { edit: 'addSlide', where: 'end', layout: 'Blank' },
      {
        edit: 'addPicture',
        name: 'Logo',
        at: 'Slide 1',
        upload,
        description: 'Red',
        position: { x: 100, y: 70, width: 120 },
      },
    ])
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + encodeURIComponent(picture))
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click({ timeout: 12000 })
    await page.getByRole('button', { name: 'Replace', exact: true }).waitFor({ timeout: 8000 })
    const filter = page.getByLabel('Picture filter', { exact: true })
    expect(await filter.count()).toBe(1)
    const read = { id, what: 'object', place: picture }
    const effects = Schema.Struct({
      bounds: Schema.Struct({ x: Schema.Finite, y: Schema.Finite, width: Schema.Finite, height: Schema.Finite }),
      glow: Schema.optional(Schema.Struct({ radius: Schema.Finite })),
      reflection: Schema.optional(
        Schema.Struct({ distance: Schema.Finite, length: Schema.Finite, opacity: Schema.Finite }),
      ),
      filter: Schema.optional(Schema.String),
    })
    const see = async () =>
      listIn(await mcp.do('fetch', read), 'objects', Schema.Struct({ picture: Schema.Struct({ effects }) }))[0]?.picture
        .effects
    const changed = async () => (await see())?.filter
    await filter.selectOption('grayscale')
    await until(changed, 'grayscale', 10)
    const glowing = page.getByLabel('Glow', { exact: true })
    await glowing.check()
    const radius = page.getByLabel(/^Glow radius/)
    await radius.fill('8')
    await radius.press('Enter')
    await until(async () => (await see())?.glow?.radius, 8, 10)
    await page.getByLabel('Reflection', { exact: true }).check()
    const distance = page.getByLabel(/^Reflection distance/)
    await distance.fill('6')
    await distance.press('Enter')
    await until(async () => (await see())?.reflection?.distance, 6, 10)
    expect(await see()).toMatchObject({
      bounds: { x: 92, y: 62, width: 136, height: 104 },
      filter: 'grayscale',
      glow: { radius: 8 },
      reflection: { distance: 6, length: 0.5 },
    })
    const detail = { id, what: 'capabilities', place: 'setShapeStyle' }
    for (const client of [http, mcp]) {
      const info = await client.do('fetch', detail)
      expect(info).toMatchObject({ operations: [{ name: 'setShapeStyle', permission: 'allowed' }] })
      for (const name of ['filter', 'glow', 'reflection']) expect(JSON.stringify(info)).toContain(name)
    }
    const action = { edit: 'setShapeStyle', shapes: [picture], look: { filter: 'sepia' } }
    expect(await viewer.tryEdit(id, [action])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', read)).toHaveProperty('refused', 'not_found')
    expect(
      await http.tryEdit(id, [{ ...action, look: { reflection: { length: 0, opacity: 1, distance: 4 } } }]),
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
    await until(() => filter.inputValue(), 'sepia', 10)
    const copy = await importCopy(boss, id, 'pptx', await given(http, id), acme.shared)
    const undo = await http.do('undo', { of: [idIn(first, 'change')] })
    await until(() => filter.inputValue(), 'grayscale', 10)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    await until(() => filter.inputValue(), 'sepia', 10)
    const prior = await mcp.do('fetch', read)
    await filter.selectOption('none')
    await until(changed, undefined, 10)
    expect(
      await mcp.send('edit', {
        ...request,
        request: idIn(prior, 'request'),
        seen: [idIn(prior, 'seen')],
        baseRevision: numberIn(prior),
        changeId: mcp.changeId(),
      }),
    ).toHaveProperty('refused', 'changed_since')
    expect(await http.do('fetch', { ...read, id: copy })).toMatchObject({
      objects: [{ picture: { effects: { filter: 'sepia', glow: { radius: 8 }, reflection: { distance: 6 } } } }],
    })
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
