import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sheetWith } from '../server/changed-in-office.ts'
import { agentOf, good, idIn, joins } from '../server/test-office.ts'
import { saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

async function bottom(page: Page, colour: string) {
  return page.locator('.ao-grid-picture').evaluate((node, ink) => {
    const grid = node instanceof HTMLCanvasElement ? node.getContext('2d') : null
    const sample = document.createElement('canvas').getContext('2d')
    if (grid === null || sample === null) throw new Error('The visible sheet needs a drawing surface')
    sample.fillStyle = ink
    sample.fillRect(0, 0, 1, 1)
    const [red, green, blue] = sample.getImageData(0, 0, 1, 1).data
    const { width, height } = grid.canvas
    const { data } = grid.getImageData(0, 0, width, height)
    for (let y = height - 1; y >= 0; y--) {
      let run = 0
      for (let x = 0; x < width; x++) {
        const index = 4 * (y * width + x)
        run =
          data[index] === red && data[index + 1] === green && data[index + 2] === blue && data[index + 3] === 255
            ? run + 1
            : 0
        if (run >= 24) return y
      }
    }
    return -1
  }, colour)
}
it('E01 T12 shows an agent selection in the live grid and sends the editor selection back [cap:SH-63] [cap:ACTION-SESSION]', async () => {
  const site = await Site.open()
  try {
    const team = await site.found(),
      { boss, shared } = team
    const member = await joins(site.office, team, 'devon', 'editor')
    const actor = await agentOf(member)
    const colour = good(await site.office.settings.me(member.key)).person.colour
    const id = await sheetWith(boss, 'Shared plan', [[1, 2]], shared)
    const { page } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    await page.getByRole('grid').waitFor()
    await saved(page)
    await toCell(page, 'B2')
    const edge = () => bottom(page, colour)
    const before = await edge()
    const send = (command: object) => actor.do('session', { id, command })
    const session = idIn(await send({ action: 'join', baseRevision: 1, selection: 'Sheet1!D7:E7' }), 'session')
    const shown = Schema.Struct({
      selection: Schema.String,
      people: Schema.Array(Schema.Struct({ selection: Schema.optional(Schema.String) })),
    })
    const inspect = async () => Schema.decodeUnknownSync(shown)(await send({ action: 'observe', session }))
    await until(async () => (await inspect()).people.some((p) => p.selection === 'Sheet1!B2'), true)
    await until(async () => (await edge()) > before, true)
    const row = await edge()
    await member.edit(id, [{ edit: 'insertRows', before: 'Sheet1!5', count: 2 }])
    await until(async () => (await edge()) > row, true)
    expect((await inspect()).selection).toBe('Sheet1!D9:E9')
    await toCell(page, 'C3')
    await until(async () => (await inspect()).people.some((p) => p.selection === 'Sheet1!C3'), true)
    expect(await send({ action: 'leave', session, sequence: 1 })).toHaveProperty('status', 'left')
    await until(edge, before)
  } finally {
    await site.close()
  }
}, 120000)
