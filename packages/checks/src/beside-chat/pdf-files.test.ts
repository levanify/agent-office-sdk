import { readFile } from 'node:fs/promises'
import { unpackFiles } from '@office/ooxml'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { company, good, idIn, joins } from '../server/test-office.ts'
import { placedPdf } from '../server/placed-pdf.cases.ts'
import { sent } from '../server/changed-in-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('L09 previews PDF page selections and downloads combined and split files without changing the source [cap:PD-23] [cap:PD-24] [cap:ACTION-DOWNLOAD]', async () => {
  const site = await Site.open({ pdfPages: true })
  try {
    const team = await company(site.office, 'sheets')
    const create = async (title: string) =>
      idIn(
        await team.boss.do('create', {
          type: 'pdf',
          title,
          from: await sent(team.boss, title + '.pdf', placedPdf()),
          in: team.shared,
        }),
      )
    const id = await create('Main')
    const other = await create('Another')
    const { page } = await site.as(team.boss, '/files/' + id, { width: 1180, height: 900 })
    const visitor = await site.as(await joins(site.office, team, 'viewer', 'viewer'), '/files/' + id, {
      width: 600,
      height: 800,
    })
    await visitor.page.getByRole('img', { name: 'PDF page 1 of 2' }).waitFor()
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const job = 'Combine or split'
    expect(await visitor.page.getByRole('button', { name: job }).count()).toBe(0)
    await page.getByRole('img', { name: 'PDF page 1 of 2' }).waitFor()
    expect(await button(job).count()).toBe(1)
    await until(() => button(job).isEnabled(), true)
    await button(job).press('Enter')
    const download = async (name: string) => {
      await button('Prepare download').press('Enter')
      const link = page.getByRole('link', { name: 'Download ' + name })
      const failure = page.getByRole('region', { name: 'PDF files' }).getByRole('alert')
      await link.or(failure).waitFor()
      expect((await failure.allTextContents()).map((text) => text.replaceAll(/https?:[^\s]+/g, '[link]'))).toEqual([])
      await link.waitFor()
      const [file] = await Promise.all([page.waitForEvent('download'), link.click()])
      expect(file.suggestedFilename()).toBe(name)
      return readFile(await file.path())
    }
    const angles = (bytes: Uint8Array) => good(good(openPdf(bytes)).pageIndex()).map((entry) => entry.angle)
    await page.getByLabel('Output name').fill('Compiled')
    await page.getByLabel('Pages in this PDF').fill('2,1')
    await page.getByLabel('Additional PDFs').fill(other + ' = 1')
    await button('Review files').press('Enter')
    await page.getByText('Compiled.pdf · 3 pages').waitFor()
    expect(await page.getByText(/Revision 0 · pages/).count()).toBe(2)
    expect(angles(await download('Compiled.pdf'))).toEqual([0, 90, 90])
    await page.getByLabel('PDF task').selectOption('zip')
    await page.getByLabel('Output name').fill('Parts')
    const partitions = page.getByLabel('Named parts')
    await partitions.fill('One = 1\nBoth = 1-2')
    await button('Review files').press('Enter')
    await page.getByText('Choose each page only once.').waitFor()
    expect(await button('Prepare download').count()).toBe(0)
    await partitions.fill('Cover = 1\nEnd = 2')
    await button('Review files').press('Enter')
    await page.getByText('End.pdf · 1 page').waitFor()
    const parts = unpackFiles(await download('Parts.zip'))
    expect([...parts.keys()]).toEqual(['Cover.pdf', 'End.pdf'])
    expect([...parts.values()].map(angles)).toEqual([[90], [0]])
    expect((await team.boss.read(id, { what: 'outline' }))['revision']).toBe(0)
    expect((await team.boss.read(other, { what: 'outline' }))['revision']).toBe(0)
  } finally {
    await site.close()
  }
}, 180_000)
