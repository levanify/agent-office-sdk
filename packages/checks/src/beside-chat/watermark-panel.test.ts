import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'
it('W05 paints and clears a watermark from the header controls after reopening [cap:DO-27] [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Mark pages' }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Contract' }] },
      { edit: 'setHeaderFooter', kind: 'header', content: [{ paragraph: 'Retain this' }] },
    ])
    const agent = await agentOf(boss)
    const applied = async () =>
      JSON.stringify(await agent.read(id, { what: 'outline' })).includes('Watermark: REVIEW (35%)')
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const open = async () => {
      await page.getByRole('button', { name: 'Layout', exact: true }).click()
      await page.getByRole('menuitem', { name: 'Header, footer and page numbers', exact: true }).click()
      await page.getByRole('region', { name: 'Which pages' }).waitFor()
    }
    await open()
    const text = page.getByRole('textbox', { name: 'Watermark text' })
    expect(await text.count()).toBe(1)
    await text.fill('REVIEW')
    const opacity = page.getByRole('textbox', { name: /^Watermark opacity/ })
    await opacity.fill('35')
    await opacity.press('Enter')
    await page.getByRole('button', { name: 'Apply watermark', exact: true }).click()
    await until(applied, true)
    await page.reload()
    await open()
    const panel = page.getByRole('region', { name: 'Watermark', exact: true })
    expect(await panel.textContent()).toContain('REVIEW (35%)')
    expect(await page.getByRole('region', { name: 'Header', exact: true }).textContent()).toContain('Retain this')
    await panel.getByRole('button', { name: 'Remove watermark', exact: true }).click()
    await until(applied, false)
    expect(await page.getByRole('region', { name: 'Header', exact: true }).textContent()).toContain('Retain this')
  } finally {
    await site.close()
  }
}, 120000)
