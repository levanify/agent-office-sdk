import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { placedPdf } from '../server/placed-pdf.cases.ts'
import { sent } from '../server/changed-in-office.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 previews, inserts and removes running PDF page numbers while a viewer watches [cap:PD-26] [cap:CMD-PDF-PAGE-FURNITURE]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit pdf pageFurniture': '2026-12-23',
        'edit pdf insertPage': '2026-12-23',
      },
    },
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

    const button = (name: string) => page.getByRole('button', { name, exact: true })

    const action = button('Headers and footers')
    const open = async () => {
      await until(() => action.isEnabled(), true)
      await action.press('Enter')
      await page.getByRole('region', { name: 'Running PDF text' }).waitFor()
    }
    const read = async () => (await team.boss.read(id, { what: 'outline' }))['revision']
    expect(await other.page.getByRole('button', { name: 'Headers and footers' }).count()).toBe(0)
    await open()
    await page.getByLabel('Header template').fill('Records')
    await page.getByLabel('Footer template').fill('Page {page} of {pages}')
    await page.getByLabel('Starting number').fill('5')
    await page.getByLabel('Minimum digits').fill('2')
    await page.getByText('Page 06 of 2', { exact: true }).waitFor()
    await button('Apply running text').press('Enter')
    await until(read, 1)
    await until(async () => (await first.getAttribute('src')) !== src, true)
    const updated = await first.getAttribute('src')
    await button('Insert page').click()
    await button('Add blank page').click()
    await until(read, 2)
    const after = other.page.getByRole('img', { name: 'PDF page 1 of 3' })
    await after.waitFor()
    await until(async () => (await after.getAttribute('src')) !== updated, true)
    await page.reload()
    await openTools(page)
    await open()
    expect(await page.getByLabel('Header template').inputValue()).toBe('Records')
    await page.getByText('Page 07 of 3', { exact: true }).waitFor()
    await button('Remove running text').click()
    await until(read, 3)
    await until(() => after.getAttribute('src'), src)
    await button('Undo').click()
    await until(read, 4)
    await until(async () => (await after.getAttribute('src')) !== src, true)
    await open()
    expect(await page.getByLabel('Footer template').inputValue()).toBe('Page {page} of {pages}')
  } finally {
    await site.close()
  }
}, 180_000)
