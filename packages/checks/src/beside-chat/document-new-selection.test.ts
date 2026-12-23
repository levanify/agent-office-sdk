import { expect, it } from 'vitest'
import { textsOf } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W07 changes the word that is chosen now after the tracked changes panel was opened for another word [cap:DO-60]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Suggestions' }))
    const words = ['Budget', 'costs', 'margin', 'income']
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: words.map((paragraph) => ({ paragraph })) }])
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const caret = page.locator('textarea:focus')
    await caret.waitFor()
    await page.keyboard.press('Meta+ArrowUp')
    const spots = new Map<string, { readonly x: number; readonly y: number }>()
    for (const word of words) {
      const box = await caret.boundingBox()
      if (box === null) throw new Error('The caret has no place')
      spots.set(word, { x: box.x + 8, y: box.y + box.height / 2 })
      await page.keyboard.press('ArrowDown')
      if (word !== 'income') await until(async () => ((await caret.boundingBox())?.y ?? 0) > box.y, true, 8)
    }
    const choose = async (word: string) => {
      const spot = spots.get(word)
      if (spot === undefined) throw new Error('No place for ' + word)
      await page.mouse.dblclick(spot.x, spot.y)
      await until(async () => {
        await page.keyboard.press('ControlOrMeta+c')
        return (await page.evaluate(() => navigator.clipboard.readText())).trim()
      }, word)
    }
    const panel = (name: string) => page.getByRole('button', { name, exact: true })
    const runs = async (place: string) => JSON.stringify(await boss.read(id, { what: 'object', place }))
    await choose('Budget')
    await panel('Review').click()
    await page.getByRole('menuitem', { name: /^Tracked changes/ }).click()
    await choose('costs')
    await page.getByRole('textbox', { name: 'Replacement text' }).fill('prices')
    await panel('Suggest replacement').click()
    await until(() => textsOf(boss, id), ['Budget', 'prices', 'margin', 'income'])
    await choose('margin')
    await panel('Suggest bold').click()
    await until(async () => /"bold":true/.test(await runs('paragraph 3')), true)
    expect(await runs('paragraph 1')).not.toContain('"bold":true')
    await choose('income')
    await panel('Suggest deletion').click()
    await until(async () => (await textsOf(boss, id)).slice(0, 3), ['Budget', 'prices', 'margin'])
    await until(async () => (await textsOf(boss, id)).includes('income'), false)
  } finally {
    await site.close()
  }
}, 180_000)
