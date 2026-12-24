import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { placedPdf } from '../server/placed-pdf.cases.ts'
import { sent } from '../server/changed-in-office.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 inserts a landscape PDF page from the keyboard and updates another viewer’s page count on undo [cap:PD-19] [cap:CMD-PDF-INSERT-PAGE]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: { ...current, announced: { ...current.announced, 'edit pdf insertPage': '2026-12-22' } },
  })
  try {
    const team = await company(site.office, 'leaf')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Leaf',
        in: team.shared,
        from: await sent(team.boss, 'Leaf.pdf', placedPdf()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id, { width: 1150, height: 900 })
    await openTools(page)
    const other = await site.as(await joins(site.office, team, 'viewer', 'viewer'), '/files/' + id, {
      width: 600,
      height: 800,
    })
    await openTools(other.page)
    const first = other.page.getByRole('img', { name: 'PDF page 1 of 2' })
    const src = await first.getAttribute('src')
    const button = { name: 'Insert page', exact: true }
    expect(await other.page.getByRole('button', button).count()).toBe(0)
    await page.getByRole('button', button).press('Enter')
    await page.getByRole('spinbutton', { name: 'Page width' }).fill('200')
    await page.getByRole('spinbutton', { name: 'Page height' }).fill('300')
    await page.getByRole('combobox', { name: 'Page rotation' }).selectOption('90')
    await page.getByRole('button', { name: 'Add blank page' }).press('Enter')
    await other.page.getByRole('img', { name: 'PDF page 1 of 3' }).waitFor()
    await page.getByRole('button', { name: 'Show page 2', exact: true }).click()
    const blank = page.getByRole('img', { name: 'PDF page 2 of 3' })
    await until(
      () =>
        blank.evaluate((element) =>
          element instanceof HTMLImageElement ? [element.naturalWidth, element.naturalHeight] : [],
        ),
      [600, 400],
    )
    await page.getByRole('button', { name: 'Undo', exact: true }).click()
    await until(() => first.getAttribute('src'), src)
    expect((await team.boss.read(id, { what: 'outline' }))['revision']).toBe(2)
  } finally {
    await site.close()
  }
}, 240_000)
