import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const announced = {
  announced: Object.fromEntries(
    ['addSlide', 'addShape', 'setSlide'].map((name) => ['edit deck ' + name, '2026-12-20']),
  ),
  able: {},
}
it('D06 D12 selects two different objects and saves their shared native name without changing neighbors [cap:SL-40] [cap:CMD-DECK-SET-SLIDE]', async () => {
  const site = await Site.open({ announced })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Pair existing objects', in: shared }))
    for (const [index, slide] of ['Slide 1', 'Slide 2'].entries()) {
      await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
      const shape = { edit: 'addShape', slide, kind: 'rect' }
      await http.edit(id, [
        { ...shape, name: 'Fixed', position: { x: 100, y: 120, width: 70, height: 40 } },
        {
          ...shape,
          name: index === 0 ? 'Cost' : 'Cash',
          position: { x: 180 + index * 250, y: 220, width: 180, height: 100 },
        },
      ])
    }
    await mcp.edit(id, [{ edit: 'setSlide', slide: 'Slide 2', transition: 'morph' }])
    const { page } = await site.as(boss, '/files/' + id)
    const open = async () => {
      await page.getByRole('option', { name: /^Slide 2/ }).click({ timeout: 8000 })
      await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
      return page.getByRole('region', { name: 'Match objects', exact: true })
    }
    const panel = await open()
    expect(await panel.count()).toBe(1)
    await panel.getByRole('combobox', { name: 'From the previous slide' }).selectOption({ label: 'Cost' })
    await panel.getByRole('combobox', { name: 'On this slide' }).selectOption({ label: 'Cash' })
    await panel.getByLabel('Rename both objects').fill('!!Result')
    await panel.getByRole('button', { name: 'Pair objects', exact: true }).click({ timeout: 8000 })
    await until(
      async () => JSON.stringify(await http.send('fetch', { id, what: 'content', place: 'Slide 2/!!Result' })),
      expect.stringContaining('Slide 1/!!Result'),
      10,
    )
    expect(JSON.stringify(await http.read(id, { place: 'Slide 2/Fixed' }))).toContain('Slide 1/Fixed')
    await page.reload()
    const after = await open()
    expect(await after.getByRole('option', { name: '!!Result', exact: true }).count()).toBe(2)
  } finally {
    await site.close()
  }
}, 90000)
