import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('W02 adds a task to the selected bullet, toggles by keyboard and undoes completion alone [cap:DO-13]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Task list' }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Review' }] },
      { edit: 'setList', paragraphs: ['paragraph 1'], list: 'bullet' },
    ])
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    await page.getByRole('button', { name: 'Layout', exact: true }).click()
    await page.getByRole('menuitem', { name: 'Paragraph', exact: true }).click()
    await page.getByRole('region', { name: 'Where the text stands' }).waitFor()
    const make = page.getByRole('button', { name: 'Make a task' })
    expect(await make.count()).toBe(1)
    await make.click()
    const agent = await agentOf(boss)
    const state = async () => (await agent.read(id, { what: 'object', place: 'paragraph 1' }))['objects']
    const box = page.getByRole('checkbox', { name: /Review$/ })
    await until(state, [expect.objectContaining({ task: { label: 'Review', checked: false } })])
    await box.press('Space')
    await until(state, [expect.objectContaining({ task: { label: 'Review', checked: true } })])
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await until(state, [expect.objectContaining({ task: { label: 'Review', checked: false } })])
    expect(await box.isChecked()).toBe(false)
  } finally {
    await site.close()
  }
}, 180_000)
