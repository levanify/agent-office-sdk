import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn, listIn } from '../server/test-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const announced = {
  announced: Object.fromEntries(
    ['addSlide', 'addShape', 'setShapeStyle', 'arrangeShapes'].map((name) => ['edit deck ' + name, '2026-12-20']),
  ),
  able: {},
}
it('D08 D12 hears the objects of a slide in the order that a person or an agent gives them [cap:SL-66] [cap:CMD-DECK-ARRANGE-SHAPES]', async () => {
  const site = await Site.open({ announced })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address),
      id = idIn(await boss.do('create', { type: 'deck', title: 'Reading order', in: shared }))
    await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await http.edit(
      id,
      ['Backdrop', 'Figure', 'Heading'].map((name, i) => ({
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'rect',
        name,
        text: name,
        position: { x: 100, y: 80 + i * 90, width: 200, height: 60 },
      })),
    )
    await http.edit(id, [
      { edit: 'setShapeStyle', shapes: ['Slide 1/Figure'], look: { description: 'Two lines cross in May' } },
    ])
    await mcp.edit(id, [{ edit: 'arrangeShapes', shapes: ['Slide 1/Heading'], read: 'listed' }])
    const inside = Schema.Struct({ place: Schema.String }),
      places = async (): Promise<readonly string[]> =>
        listIn(await http.do('fetch', { id, what: 'content', place: 'Slide 1' }), 'text', inside).map(
          (entry) => entry.place.split('/').at(-1) ?? '',
        )
    expect(await places()).toEqual(['Heading', 'Backdrop', 'Figure'])
    expect(JSON.stringify(await mcp.do('fetch', { id, what: 'object', place: 'Slide 1/Figure' }))).toContain(
      'Two lines cross in May',
    )
    const { page } = await site.as(boss, '/files/' + id),
      spoken = page.getByRole('list', { name: 'On this slide' }).getByRole('listitem')
    await until(
      async () => (await spoken.allTextContents()).map((t) => t.split(':')[0]),
      ['Heading', 'Backdrop', 'Figure'],
    )
    expect((await spoken.allTextContents())[2]).toContain('Two lines cross in May')
    const keys = page.getByRole('textbox', { name: /^(Slide 1|Heading|Backdrop|Figure)$/ })
    await keys.focus()
    for (const name of ['Heading', 'Backdrop', 'Figure']) {
      await page.keyboard.press('Tab')
      await until(() => keys.getAttribute('aria-label'), name)
    }
    await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
    const order = page.getByRole('group', { name: 'Reading order' })
    expect(await order.getByRole('status').textContent()).toBe('Read aloud 3 of 3')
    await order.getByRole('button', { name: 'Read earlier' }).click({ timeout: 8000 })
    await until(places, ['Heading', 'Figure', 'Backdrop'])
    await page.reload()
    await until(
      async () => (await spoken.allTextContents()).map((t) => t.split(':')[0]),
      ['Heading', 'Figure', 'Backdrop'],
    )
  } finally {
    await site.close()
  }
}, 90_000)
