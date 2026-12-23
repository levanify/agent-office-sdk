import { isRefusal } from '@office/core'
import { read, readDeck } from '@office/deck'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { idIn, numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const announced = { announced: { 'edit deck addSlide': '2026-12-20', 'edit deck addInk': '2026-12-20' }, able: {} }
it('D12 D08 saves the drawn stroke without a mark dragged off the slide edge and reports a slide with nothing to save [cap:SL-49] [cap:CMD-DECK-ADD-INK]', async () => {
  const site = await Site.open({ announced })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Review', in: shared }))
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const revision = async () => numberIn(await boss.do('fetch', { id, what: 'outline' }))
    const before = await revision()
    const { context, page } = await site.as(boss, '/files/' + id)
    const opened = context.waitForEvent('page', { timeout: 10000 })
    await page.getByRole('button', { name: 'Presenter view', exact: true }).click({ timeout: 8000 })
    const audience = await opened
    await audience.getByLabel('Slide 1', { exact: true }).waitFor({ timeout: 6000 })
    const panel = page.getByRole('dialog', { name: 'Presenter view', exact: true })
    const button = (name: string) => panel.getByRole('button', { name, exact: true })
    await button('Draw on slide').click()
    const box = await audience.locator('svg').boundingBox()
    if (box === null) throw new Error('Missing ink overlay')
    const { mouse } = audience,
      lines = audience.locator('svg polyline'),
      middle = Math.round(box.y + box.height / 2)
    await mouse.move(box.x, middle)
    await mouse.down()
    await mouse.move(box.x - 40, middle, { steps: 2 })
    await mouse.up()
    const places = await lines.evaluateAll((all) =>
      all.map((line) =>
        line instanceof SVGPolylineElement
          ? Array.from(line.points, ({ x, y }) => `${x.toFixed(3)} ${y.toFixed(3)}`)
          : [],
      ),
    )
    expect(places).toHaveLength(1)
    expect(places[0]?.length).toBeGreaterThan(1)
    expect(new Set(places[0]).size).toBe(1)
    await button('Save ink').click()
    await until(() => panel.getByText('Draw a stroke before saving.', { exact: true }).count(), 1, 4)
    expect(await revision()).toBe(before)
    await mouse.move(box.x + box.width * 0.25, middle)
    await mouse.down()
    await mouse.move(box.x + box.width * 0.75, middle, { steps: 4 })
    await mouse.up()
    await until(() => lines.count(), 2, 4)
    await button('Save ink').click()
    await until(() => lines.count(), 0, 4)
    await until(revision, before + 1, 8)
    const { deck } = readDeck(await given(boss, id))
    const saved = read(deck, { what: 'content', role: 'editor', place: 'Slide 1/Ink 1', after: undefined, limit: 100 })
    if (isRefusal(saved)) throw new Error('Missing saved ink')
    const strokes = saved.text?.[0]?.ink
    expect(strokes).toHaveLength(1)
    expect(strokes?.[0]?.[0]?.x).toBeCloseTo(0.25, 2)
    expect(strokes?.[0]?.at(-1)?.x).toBeCloseTo(0.75, 2)
  } finally {
    await site.close()
  }
}, 90000)
