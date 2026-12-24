import { readFile } from 'node:fs/promises'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { company, good, idIn } from '../server/test-office.ts'
import { placedPdf } from '../server/placed-pdf.cases.ts'
import { sent } from '../server/changed-in-office.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 prepares a single selected PDF for direct download on a local address [cap:PD-24] [cap:ACTION-DOWNLOAD]', async () => {
  const site = await Site.open({ pdfPages: true })
  try {
    const { boss, shared } = await company(site.office, 'paper')
    const id = idIn(
      await boss.do('create', {
        type: 'pdf',
        title: 'Proof',
        from: await sent(boss, 'Proof.pdf', placedPdf()),
        in: shared,
      }),
    )
    const { page } = await site.as(boss, '/files/' + id, { width: 850, height: 800 })
    await openTools(page)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await until(() => button('Combine or split').isEnabled(), true)
    await button('Combine or split').click()
    await page.getByLabel('PDF task').selectOption('pdf')
    await page.getByLabel('Output name').fill('Selected')
    await page.getByLabel('Pages in this PDF').fill('2')
    await button('Review files').click()
    await page.getByText('Selected.pdf · 1 page').waitFor()
    await button('Prepare download').click()
    const link = page.getByRole('link', { name: 'Download Selected.pdf' })
    const failure = page.getByRole('region', { name: 'PDF files' }).getByRole('alert')
    await link.or(failure).waitFor()
    expect((await failure.allTextContents()).map((text) => text.replaceAll(/https?:[^\s]+/g, '[link]'))).toEqual([])
    await link.waitFor()
    const [file] = await Promise.all([page.waitForEvent('download'), link.click()])
    expect(file.suggestedFilename()).toBe('Selected.pdf')
    const read = good(openPdf(await readFile(await file.path())))
    expect(read.count).toBe(1)
    expect(read.images().map((item) => item.id)).toEqual(['i_B'])
  } finally {
    await site.close()
  }
}, 180_000)
