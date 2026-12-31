import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { placesOf } from '../server/shape-places.ts'
import { agentOf, good, idIn, joins } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const outlined = (page: Page, colour: string): Promise<number> =>
  page.locator('canvas').evaluateAll((all, ink) => {
    const sample = document.createElement('canvas').getContext('2d')
    if (sample === null) throw new Error('The slide needs a drawing surface')
    sample.fillStyle = ink
    sample.fillRect(0, 0, 1, 1)
    const [red, green, blue] = sample.getImageData(0, 0, 1, 1).data
    let left = -1
    for (const node of all) {
      const drawn = node instanceof HTMLCanvasElement ? node.getContext('2d') : null
      if (drawn === null || node.clientWidth < 300 || drawn.canvas.width === 0) continue
      const { width, height } = drawn.canvas,
        { data } = drawn.getImageData(0, 0, width, height)
      for (let x = 0; x < width && left < 0; x++) {
        let run = 0
        for (let y = 0; y < height; y++) {
          const i = 4 * (y * width + x)
          run = data[i] === red && data[i + 1] === green && data[i + 2] === blue && data[i + 3] === 255 ? run + 1 : 0
          if (run >= 24) {
            left = x
            break
          }
        }
      }
    }
    return left
  }, colour)
it('E01 D08 moves a shape on the slide while an agent selects another and both keep the saved positions [cap:SL-51]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'addShape', 'setPosition', 'groupShapes'].map((name) => ['edit deck ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const member = await joins(site.office, team, 'devon', 'editor'),
      agent = await agentOf(member)
    const colour = good(await site.office.settings.me(member.key)).person.colour
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Together', in: shared }))
    const box = (name: string, x: number) => ({
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'rect',
      name,
      position: { x, y: 60, width: 80, height: 60 },
    })
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }, box('One', 90), box('Two', 400)])
    const { page } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    const strip = page.getByRole('listbox', { name: 'Slides' })
    await strip.getByRole('option', { name: 'Slide 1', exact: true }).click({ timeout: 8000 })
    await strip.press('ArrowRight')
    await page.keyboard.press('Tab')
    const Reply = Schema.Struct({
      session: Schema.optional(Schema.String),
      selection: Schema.optional(Schema.String),
      people: Schema.optional(Schema.Array(Schema.Struct({ selection: Schema.optional(Schema.String) }))),
    })
    const send = async (command: object) =>
      Schema.decodeUnknownSync(Reply)(await agent.send('session', { id, changeId: agent.changeId(), command }))
    const revision = Number((await agent.do('fetch', { id, what: 'outline' }))['revision'])
    expect(await outlined(page, colour)).toBe(-1)
    const { session, selection } = await send({ action: 'join', baseRevision: revision, selection: 'Slide 1/Two' })
    expect(selection).toBe('Slide 1/Two')
    const observe = () => send({ action: 'observe', session })
    await until(async () => (await observe()).people?.map((c) => c.selection), ['Slide 1/One'], 10)
    await until(async () => (await outlined(page, colour)) > 0, true, 10)
    const edge = await outlined(page, colour)
    await page.keyboard.press('Shift+ArrowRight')
    const spots = () => placesOf(boss, id)
    await until(spots, { One: 100, Two: 400 }, 10)
    expect(await outlined(page, colour)).toBe(edge)
    expect((await observe()).selection).toBe('Slide 1/Two')
    await agent.edit(id, [{ edit: 'setPosition', shapes: ['Slide 1/Two'], x: 500 }])
    await until(async () => (await outlined(page, colour)) > edge, true, 10)
    await until(spots, { One: 100, Two: 500 }, 10)
    await send({ action: 'leave', session, sequence: 1 })
    await until(() => outlined(page, colour), -1, 10)
  } finally {
    await site.close()
  }
}, 120000)
