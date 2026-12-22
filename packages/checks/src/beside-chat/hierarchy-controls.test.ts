import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W01 edits and reparents a SmartArt hierarchy in the editor [cap:DO-40]', async () => {
  const current = await ownList()
  const site = await Site.open({
    announced: { ...current, announced: { ...current.announced, 'edit document diagram': '2026-12-22' } },
  })
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Hierarchy controls' }))
    const { page } = await site.as(boss, '/files/' + id, { width: 1640, height: 980 })
    const agent = await agentOf(boss)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const limit = { timeout: 8000 }
    await button('Insert').click(limit)
    await page.getByRole('menuitem', { name: 'Picture', exact: true }).click(limit)
    const dialog = page.getByRole('dialog')
    await dialog.waitFor(limit)
    const create = dialog.getByRole('button', { name: 'Add hierarchy', exact: true })
    expect(await create.count()).toBe(1)
    await create.click(limit)
    const picker = page.getByRole('combobox', { name: 'Hierarchy node', exact: true })
    await picker.waitFor(limit)
    const read = async () => JSON.stringify(await agent.read(id, { what: 'object', place: 'picture 1' }))
    await until(read, expect.stringContaining('"layout":"down"'), 8)
    const label = page.getByRole('textbox', { name: 'Node label', exact: true })
    await label.fill('Operations', limit)
    await button('Rename node').click(limit)
    await until(read, expect.stringContaining('Operations'), 8)
    await button('Add child').click(limit)
    await until(read, expect.stringContaining('"id":2,"parent":1'), 8)
    await picker.selectOption('2', limit)
    await label.fill('London', limit)
    await button('Rename node').click(limit)
    await until(read, expect.stringContaining('London'), 8)
    await button('Promote node').click(limit)
    await until(read, expect.stringContaining('"id":2,"parent":null'), 8)
    await button('Demote node').click(limit)
    await until(read, expect.stringContaining('"id":2,"parent":1'), 8)
    await page.getByRole('combobox', { name: 'Hierarchy layout', exact: true }).selectOption('right', limit)
    await until(read, expect.stringContaining('"layout":"right"'), 8)
    await page.reload()
    await page.getByRole('textbox', { name: 'Document' }).waitFor(limit)
    expect(await read()).toContain('Operations')
    expect(await read()).toContain('London')
  } finally {
    await site.close()
  }
}, 180000)
