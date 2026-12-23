import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W05 changes the binding without moving the margin control and reopens the selected border [cap:DO-28] [cap:CMD-DOCUMENT-SET-SECTION]', async () => {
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
    const gutter = page.getByRole('textbox', { name: /^Gutter( pt)?$/ })
    expect(await gutter.count()).toBe(1)
    await gutter.fill('15')
    await gutter.press('Enter')
    await until(() => includes('15 pt left gutter'), true)
    expect(await page.getByRole('textbox', { name: /^Left( pt)?$/ }).inputValue()).toBe('54')
    const style = page.getByRole('combobox', { name: 'Border style', exact: true })
    await style.selectOption('dashed')
    await until(() => includes('top dashed'), true)
    const binding = page.getByRole('combobox', { name: 'Binding side', exact: true })
    await binding.selectOption('right')
    await until(() => includes('15 pt right gutter'), true)
    await page.reload()
    await show()
    expect(await gutter.inputValue()).toBe('15')
    expect(await binding.inputValue()).toBe('right')
    expect(await style.inputValue()).toBe('dashed')
    await style.selectOption('none')
    await until(() => includes('top dashed'), false)
    expect(await includes('15 pt right gutter')).toBe(true)
  } finally {
    await site.close()
  }
}, 180_000)
it('W05 keeps later-page stroke and stacking settings after a page panel reload [cap:DO-28-EXT] [cap:DO-28] [cap:CMD-DOCUMENT-SET-SECTION]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Print frames' }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Cover' }, { paragraph: 'Body' }] },
      { edit: 'insertBreak', kind: 'page', where: { before: 'paragraph 2' } },
    ])
    const agent = await agentOf(boss)
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const choose = (name: string) => page.getByRole('combobox', { name, exact: true })
    const show = async () => {
      await page.getByRole('button', { name: 'Layout', exact: true }).click()
      await page.getByRole('menuitem', { name: 'Page and sections', exact: true }).click()
      await page.getByRole('region', { name: 'Paper' }).waitFor()
    }
    await show()
    expect(await choose('Border pages').count()).toBe(1)
    for (const [name, value, words] of [
      ['Border style', 'triple', 'top triple'],
      ['Border pages', 'notFirstPage', 'except the first'],
      ['Border layer', 'back', 'behind text'],
    ] as const) {
      await choose(name).selectOption(value)
      await until(async () => JSON.stringify(await agent.read(id, { what: 'outline' })).includes(words), true)
    }
    await page.reload()
    await show()
    expect(await choose('Border style').inputValue()).toBe('triple')
    expect(await choose('Border pages').inputValue()).toBe('notFirstPage')
    expect(await choose('Border layer').inputValue()).toBe('back')
  } finally {
    await site.close()
  }
}, 180_000)
