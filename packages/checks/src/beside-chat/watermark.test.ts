import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { placedPdf } from '../server/placed-pdf.cases.ts'
import { sent } from '../server/changed-in-office.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 applies, updates and removes a PDF background while a viewer watches [cap:PD-27] [cap:CMD-PDF-WATERMARK]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit pdf watermark': '2026-12-23',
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

    const action = button('Watermarks')
    const open = async () => {
      await until(() => action.isEnabled(), true)
      await action.press('Enter')
      await page.getByRole('region', { name: 'PDF watermark' }).waitFor()
    }
    const read = async () => (await team.boss.read(id, { what: 'outline' }))['revision']
    expect(await other.page.getByRole('button', { name: 'Watermarks' }).count()).toBe(0)
    await open()
    await page.getByLabel('Mark text').fill('Review')
    await page.getByLabel('Mark opacity').fill('0.25')
    await page.getByText('Review · 25% · 2 pages', { exact: true }).waitFor()
    await button('Apply watermark').press('Enter')
    await until(read, 1)
    await until(async () => (await first.getAttribute('src')) !== src, true)
    const lower = await first.getAttribute('src')
    await page.reload()
    await openTools(page)
    await open()
    expect(await page.getByLabel('Mark text').inputValue()).toBe('Review')
    await page.getByLabel('Mark opacity').fill('0.7')
    await button('Apply watermark').click()
    await until(read, 2)
    await until(async () => (await first.getAttribute('src')) !== lower, true)
    await open()
    await button('Remove watermark').click()
    await until(read, 3)
    await until(() => first.getAttribute('src'), src)
    await button('Undo').click()
    await until(read, 4)
    await until(async () => (await first.getAttribute('src')) !== src, true)
    await open()
    expect(await page.getByLabel('Mark opacity').inputValue()).toBe('0.7')
  } finally {
    await site.close()
  }
}, 180_000)
