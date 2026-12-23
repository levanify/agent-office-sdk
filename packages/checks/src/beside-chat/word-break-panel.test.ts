import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W04 sets hyphenation for every section and keeps an invalid draft out of the saved document [cap:DO-26] [cap:CMD-DOCUMENT-SET-SECTION]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Printing' }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Annex' }] },
      { edit: 'setSection', section: 'all', margins: { left: 54 } },
    ])
    const agent = await agentOf(boss)
    const includes = async (text: string) => JSON.stringify(await agent.read(id, { what: 'outline' })).includes(text)
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const show = async () => {
      await page.getByRole('button', { name: 'Layout', exact: true }).click()
      await page.getByRole('menuitem', { name: 'Page and sections', exact: true }).click()
      await page.getByRole('region', { name: 'Paper' }).waitFor()
    }
    await show()
    const on = page.getByRole('checkbox', { name: 'Automatic hyphenation', exact: true })
    expect(await on.count()).toBe(1)
    expect(await on.isChecked()).toBe(false)
    await on.check()
    await until(() => includes('en-US hyphenation'), true)
    const zone = page.getByRole('textbox', { name: /^Hyphenation zone( pt)?$/ })
    await zone.fill('4.5')
    await zone.press('Enter')
    await until(() => includes('4.5 pt zone'), true)
    const words = page.getByRole('textbox', { name: 'Hyphenation exceptions', exact: true })
    const apply = page.getByRole('button', { name: 'Apply exceptions', exact: true })
    await words.fill('hyp--henation')
    await apply.click()
    expect(await words.inputValue()).toBe('hyp--henation')
    expect(await page.getByRole('alert').filter({ hasText: 'Check the spelling' }).count()).toBe(1)
    expect(await includes('hyp--henation')).toBe(false)
    await words.fill('hyp-henation\nassociate')
    await apply.click()
    await until(() => includes('hyp-henation'), true)
    await page.reload()
    await show()
    expect(await on.isChecked()).toBe(true)
    expect(await zone.inputValue()).toBe('4.5')
    expect(await words.inputValue()).toBe('hyp-henation\nassociate')
    await words.fill('')
    await apply.click()
    await until(() => includes('0 exceptions'), true)
    await on.uncheck()
    await until(() => includes('en-US hyphenation'), false)
  } finally {
    await site.close()
  }
}, 180_000)
