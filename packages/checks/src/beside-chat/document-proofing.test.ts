import { expect, it } from 'vitest'
import { textsOf } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W01 W02 reviews one paragraph or the whole document and applies only the chosen corrections as one change [cap:DO-08]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Proofing' }))
    const initial = ['Teh color of of paper', 'I recieve teh sum']
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: initial.map((paragraph) => ({ paragraph })) }])
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const tick = (name: string) => page.getByRole('checkbox', { name, exact: true })
    const texts = () => textsOf(boss, id)
    await page.locator('textarea:focus').waitFor()
    await page.keyboard.press('ControlOrMeta+f')
    await page.getByRole('combobox', { name: 'Proofing language' }).selectOption('en-GB', { timeout: 6000 })
    await page.getByRole('combobox', { name: 'Review text in' }).selectOption('paragraph')
    await button('Review spelling').click()
    expect(await tick('recieve → receive').count()).toBe(0)
    await tick('Teh → The').check()
    await button('Ignore').first().click()
    expect(await tick('Teh → The').count()).toBe(0)
    expect(await button('Apply selected corrections').isDisabled()).toBe(true)
    await tick('color → colour').check()
    await tick('Remove repeated “of”').check()
    await button('Apply selected corrections').click()
    const corrected = ['Teh colour of paper', initial[1]]
    await until(texts, corrected, 10)
    const history = page.getByRole('toolbar', { name: 'Editing' })
    await history.getByRole('button', { name: /^Undo/ }).click()
    await until(texts, initial, 10)
    await history.getByRole('button', { name: /^Redo/ }).click()
    await until(texts, corrected, 10)

    await page.getByRole('combobox', { name: 'Review text in' }).selectOption('document')
    await button('Review spelling').click()
    await tick('recieve → receive').check()
    await boss.edit(id, [{ edit: 'setText', at: 'paragraph 2', text: 'A colleague rewrote teh line' }])
    await page.getByText('Review spelling again.').waitFor()
    expect(await tick('recieve → receive').count()).toBe(0)
    await button('Review spelling').click()
    await tick('teh → the').check()
    await button('Apply selected corrections').click()
    const final = ['Teh colour of paper', 'A colleague rewrote the line']
    await until(texts, final, 10)
    await page.reload()
    await page.locator('textarea:focus').waitFor()
    expect(await texts()).toEqual(final)
  } finally {
    await site.close()
  }
}, 180_000)
