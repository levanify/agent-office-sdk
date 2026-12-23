import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W04 edits the selected Word equation after reload and undoes removal in the editor [cap:DO-43]', async () => {
  const current = await ownList()
  const site = await Site.open({
    announced: { ...current, announced: { ...current.announced, 'edit document equation': '2026-12-23' } },
  })
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Model equations' }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Value' }] }])
    const { page } = await site.as(boss, '/files/' + id, { width: 1640, height: 980 })
    const agent = await agentOf(boss)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const limit = { timeout: 8000 }
    const first = '\\frac{x}{\\sqrt{y}}',
      next = '\\frac{x^{2}}{\\sqrt{z}}'
    const read = async () => JSON.stringify((await agent.read(id, { what: 'object', place: 'paragraph 1' }))['objects'])
    const open = async () => {
      await button('Insert').click(limit)
      await page.getByRole('menuitem', { name: 'Picture', exact: true }).waitFor(limit)
      const item = page.getByRole('menuitem', { name: 'Equation', exact: true })
      expect(await item.count()).toBe(1)
      await item.click(limit)
    }
    const formula = page.getByRole('textbox', { name: 'Math expression', exact: true })
    await open()
    await formula.fill(first, limit)
    await button('Insert equation').click(limit)
    await until(read, expect.stringContaining(JSON.stringify(first)), 8)
    await page.reload()
    await page.getByRole('textbox', { name: 'Document' }).waitFor(limit)
    await open()
    const selector = page.getByRole('combobox', { name: 'Equation to edit', exact: true })
    await selector.selectOption('1', limit)
    expect(await formula.inputValue(limit)).toBe(first)
    await formula.fill(next, limit)
    await button('Update equation').click(limit)
    await until(read, expect.stringContaining(JSON.stringify(next)), 8)
    await open()
    await selector.selectOption('1', limit)
    await button('Remove equation').click(limit)
    await until(async () => (await read()).includes('"equations"'), false, 8)
    await page.getByRole('button', { name: /^Undo\b/ }).click(limit)
    await until(read, expect.stringContaining(JSON.stringify(next)), 8)
  } finally {
    await site.close()
  }
}, 180000)
