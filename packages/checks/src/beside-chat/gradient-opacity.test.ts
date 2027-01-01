import { OfficePackage, at, attribute, everyElement } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn, listIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D08 A07 preserves the theme reference and tint when changing the opacity of a gradient stop [cap:SL-25] [cap:CMD-DECK-SET-SHAPE-STYLE]', async () => {
  const site = await Site.open({})
  try {
    const acme = await site.found(),
      boss = acme.boss,
      http = overHttp(await agentOf(boss), site.address).caller
    const id = idIn(await http.do('create', { type: 'deck', title: 'Tint', in: acme.shared }))
    const place = 'Slide 1/Badge'
    await http.edit(id, [
      { edit: 'addSlide', where: 'end', layout: 'Blank' },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'rect',
        name: 'Badge',
        position: { x: 50, y: 40, width: 120, height: 60 },
        look: { fill: { angle: 0, from: { theme: 'accent2', lighter: 0.25 }, to: '#111122' } },
      },
    ])
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + encodeURIComponent(place))
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click({ timeout: 12000 })
    const alpha = page.getByLabel(/^Stop 1 opacity/)
    await alpha.fill('40', { timeout: 8000 })
    await alpha.press('Enter')
    const read = { id, what: 'object', place }
    const entry = Schema.Struct({
      shapePaint: Schema.Struct({
        fill: Schema.Struct({ stops: Schema.Array(Schema.Struct({ opacity: Schema.Finite })) }),
      }),
    })
    await until(
      async () => listIn(await http.do('fetch', read), 'objects', entry)[0]?.shapePaint.fill.stops[0]?.opacity,
      0.4,
      10,
    )
    const pack = OfficePackage.open(await given(http, id))
    const tree = pack.xml(pack.paths.find((path) => /^ppt\/slides\/[^/]+\.xml$/.test(path)) ?? '')
    if (!tree) throw new Error('Missing slide')
    const stops = [...everyElement(tree)].filter((node) => node.name === 'a:gs')
    const first = at(stops[0], 'a:schemeClr')
    expect(attribute(first, 'val')).toBe('accent2')
    expect(attribute(at(first, 'a:lumMod'), 'val')).toBe('75000')
    expect(attribute(at(first, 'a:lumOff'), 'val')).toBe('25000')
    expect(attribute(at(first, 'a:alpha'), 'val')).toBe('40000')
    expect(attribute(at(stops[1], 'a:srgbClr'), 'val')).toBe('111122')
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
