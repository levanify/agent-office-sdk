import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W01 creates and connects drawing shapes and revises a text box in the editor [cap:DO-39]', async () => {
  const current = await ownList()
  const site = await Site.open({
    announced: { ...current, announced: { ...current.announced, 'edit document drawing': '2026-12-22' } },
  })
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Drawing controls' }))
    const { page } = await site.as(boss, '/files/' + id, { width: 1640, height: 980 })
    const agent = await agentOf(boss)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const limit = { timeout: 8000 }
    await button('Insert').click(limit)
    await page.getByRole('menuitem', { name: 'Picture', exact: true }).click(limit)
    const dialog = page.getByRole('dialog')
    await dialog.waitFor(limit)
    const create = dialog.getByRole('button', { name: 'Add drawing', exact: true })
    expect(await create.count()).toBe(1)
    await create.click(limit)
    const picker = page.getByRole('combobox', { name: 'Selected shape', exact: true })
    await picker.waitFor(limit)
    const text = page.getByRole('textbox', { name: 'Shape text', exact: true })
    await text.fill('Forecast', limit)
    await button('Save shape').click(limit)
    await button('Add shape').click(limit)
    await picker.selectOption('2', limit)
    await text.fill('Delivery', limit)
    await button('Save shape').click(limit)
    await button('Connect shapes').click(limit)
    const read = async () => JSON.stringify(await agent.read(id, { what: 'object', place: 'picture 1' }))
    await until(read, expect.stringContaining('"connectors":[{'), 8)
    await picker.selectOption('1', limit)
    await text.fill('Updated forecast', limit)
    await button('Save shape').click(limit)
    await until(read, expect.stringContaining('Updated forecast'), 8)
    await page.reload()
    await page.getByRole('textbox', { name: 'Document' }).waitFor(limit)
    expect(await read()).toContain('Delivery')
    expect(await read()).toContain('Updated forecast')
  } finally {
    await site.close()
  }
}, 180000)
