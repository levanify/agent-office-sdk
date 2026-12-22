import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W05 uploads and clears an image watermark over a letterhead without overwriting its table [cap:DO-27] [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Logo' }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Letter' }] },
      {
        edit: 'setHeaderFooter',
        kind: 'header',
        content: [{ table: { content: [['Accounts']] } }, { paragraph: 'Internal' }],
      },
    ])
    const agent = await agentOf(boss)
    const marked = async () =>
      JSON.stringify(await agent.read(id, { what: 'outline' })).includes('Watermark: Green seal (25%)')
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const open = async () => {
      await page.getByRole('button', { name: 'Layout', exact: true }).click()
      await page.getByRole('menuitem', { name: 'Header, footer and page numbers', exact: true }).click()
      await page.getByRole('region', { name: 'Watermark', exact: true }).waitFor()
    }
    await open()
    const header = page.getByRole('region', { name: 'Header', exact: true })
    expect(await header.textContent()).toContain('Accounts')
    const buffer = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg==',
      'base64',
    )
    await page.getByLabel('Picture watermark').setInputFiles({ name: 'Green_seal.png', mimeType: 'image/png', buffer })
    await until(marked, true)
    await page.reload()
    await open()
    const panel = page.getByRole('region', { name: 'Watermark', exact: true })
    expect(await panel.textContent()).toContain('Green seal (25%)')
    expect(await header.textContent()).toContain('Accounts')
    await panel.getByRole('button', { name: 'Remove watermark', exact: true }).click()
    await until(marked, false)
    expect(await header.textContent()).toContain('Internal')
  } finally {
    await site.close()
  }
}, 120000)
