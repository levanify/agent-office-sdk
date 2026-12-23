import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W04 protects an equation draft when a second editor inserts before the selected equation [cap:DO-43]', async () => {
  const current = await ownList()
  const site = await Site.open({
    announced: { ...current, announced: { ...current.announced, 'edit document equation': '2026-12-23' } },
  })
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Concurrent formula' }))
    const base = { edit: 'equation', at: 'paragraph 1' }
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Value' }] }])
    await boss.edit(id, [{ ...base, expression: 'x^{2}' }])
    const { page } = await site.as(boss, '/files/' + id, { width: 1640, height: 980 })
    const agent = await agentOf(boss)
    const limit = { timeout: 8000 }
    await page.getByRole('button', { name: 'Insert', exact: true }).click(limit)
    await page.getByRole('menuitem', { name: 'Equation', exact: true }).click(limit)
    await page.getByRole('combobox', { name: 'Equation to edit', exact: true }).selectOption('1', limit)
    const formula = page.getByRole('textbox', { name: 'Math expression', exact: true })
    await formula.fill('d^{3}', limit)
    const apply = page.getByRole('button', { name: 'Update equation', exact: true })
    expect(await apply.isEnabled()).toBe(true)
    await agent.edit(id, [{ ...base, offset: 0, expression: 'y^{2}' }])
    await until(() => apply.isEnabled(), false, 8)
    expect(await formula.inputValue(limit)).toBe('d^{3}')
    const read = JSON.stringify(await agent.read(id, { what: 'object', place: 'paragraph 1' }))
    expect(read).toContain('y^{2}')
    expect(read).toContain('x^{2}')
    expect(read).not.toContain('d^{3}')
  } finally {
    await site.close()
  }
}, 180000)
