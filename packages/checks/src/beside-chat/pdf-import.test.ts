import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { mixedPdf } from '../server/mixed-pdf.cases.ts'
import { openTools } from './hands.ts'
import { Site } from './site.ts'

it('U01 imports a mixed PDF only on enabled hosts and downloads its unchanged original [cap:WORK-K2] [cap:PD-01]', async () => {
  for (const pdfPages of [false, true]) {
    const site = await Site.open({ pdfPages })
    try {
      const { boss, shared } = await site.found()
      const { page, problems } = await site.as(boss, '/files/' + shared)
      const described = page.waitForResponse((response) => new URL(response.url()).pathname === '/v1/description')
      await page.reload()
      expect((await described).ok()).toBe(true)
      const button = (name: string) => page.getByRole('button', { name, exact: true })
      const item = (name: string) => page.getByRole('menuitem', { name, exact: true })
      await button('New').first().click()
      await item('Upload files').waitFor()
      expect(await item('PDF').count()).toBe(0)
      const [chooser] = await Promise.all([page.waitForEvent('filechooser'), item('Upload files').click()])
      const accepted = (await chooser.element().getAttribute('accept'))?.split(',')
      expect(accepted).toContain('.xlsx')
      expect(accepted?.includes('.pdf')).toBe(pdfPages)
      if (!pdfPages) {
        await chooser.setFiles([])
        continue
      }
      const buffer = Buffer.from(mixedPdf())
      await chooser.setFiles({ name: 'Print.PdF', mimeType: 'application/pdf', buffer })
      const first = page.getByRole('img', { name: 'PDF page 1 of 2' })
      await first.waitFor()
      expect(await button('Previous page').isDisabled()).toBe(true)
      await button('Next page').click()
      await page.getByRole('img', { name: 'PDF page 2 of 2' }).waitFor()
      expect(await button('Next page').isDisabled()).toBe(true)
      await button('Download').click()
      const original = item('The file as it was uploaded')
      await original.waitFor()
      expect(await page.getByRole('menuitem').count()).toBe(1)
      const [download] = await Promise.all([page.waitForEvent('download'), original.click()])
      expect(await readFile(await download.path())).toEqual(buffer)
      await page.reload()
      await openTools(page)
      await page.getByRole('region', { name: 'PDF reader' }).waitFor()
      expect(problems.filter((problem) => !problem.includes('422'))).toEqual([])
    } finally {
      await site.close()
    }
  }
}, 240_000)
