import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { placedPdf } from '../server/placed-pdf.cases.ts'
import { sent } from '../server/changed-in-office.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 previews PDF page boxes and shows the changed crop in a second browser before undo [cap:PD-25] [cap:CMD-PDF-PAGE-BOXES]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit pdf pageBoxes': '2026-12-23',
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
    const command = button('Arrange pages')
    expect(await other.page.getByRole('button', { name: 'Arrange pages' }).count()).toBe(0)
    const inspect = async () => {
      await until(() => command.isEnabled(), true)
      await command.press('Enter')
      await page.getByRole('region', { name: 'Page arrangement' }).waitFor()
    }
    await inspect()
    await button('Page boxes').click()
    await page.getByText(/Cropping does not redact/).waitFor()
    const media = page.getByLabel('Media rectangle')
    const crop = page.getByLabel('Crop rectangle')
    expect(await media.inputValue()).toBe('0 0 220 140')
    expect(await crop.inputValue()).toBe('10 20 210 120')
    await media.fill('0 0 200 120')
    expect(await button('Apply page boxes').isDisabled()).toBe(true)
    await crop.fill('20 20 180 110')
    await page.getByRole('img', { name: 'Crop preview · 90 × 160 pt' }).waitFor()
    await button('Apply page boxes').press('Enter')
    const read = async () => (await team.boss.read(id, { what: 'outline' }))['revision']
    await until(read, 1)
    const shown = page.getByRole('img', { name: 'PDF page 1 of 2' })
    await until(
      () =>
        shown.evaluate((image) => (image instanceof HTMLImageElement ? [image.naturalWidth, image.naturalHeight] : [])),
      [180, 320],
    )
    const after = await shown.getAttribute('src')
    expect(after === src).toBe(false)
    await until(() => first.getAttribute('src'), after)
    await other.page.reload()
    await openTools(other.page)
    await until(() => first.getAttribute('src'), after)
    await inspect()
    await button('Page boxes').click()
    expect(await crop.inputValue()).toBe('20 20 180 110')
    await button('Undo').click()
    await until(read, 2)
    await until(() => first.getAttribute('src'), src)
    await page.reload()
    await openTools(page)
    await until(() => shown.getAttribute('src'), src)
  } finally {
    await site.close()
  }
}, 180_000)
