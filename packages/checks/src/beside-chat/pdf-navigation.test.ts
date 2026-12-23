import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { mixedPdf } from '../server/mixed-pdf.cases.ts'
import { Site } from './site.ts'

it('L09 keeps a clicked point stationary across PDF zoom, direct page selection and history [cap:PD-03]', async () => {
  const site = await Site.open({ pdfPages: true })
  try {
    const team = await company(site.office, 'zoom')
    const reader = await joins(site.office, team, 'viewer', 'viewer')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Zoom',
        from: await sent(team.boss, 'Zoom.pdf', mixedPdf()),
        in: team.shared,
      }),
    )
    const { page } = await site.as(reader, '/files/' + id, { width: 1200, height: 900 })
    const region = page.getByRole('region', { name: 'PDF reader' })
    const image = (n: number) => region.getByRole('img', { name: 'PDF page ' + n + ' of 2', exact: true })
    const button = (name: string) => region.getByRole('button', { name, exact: true })
    const measure = async () => {
      const box = await image(1).boundingBox()
      if (box === null) throw Error('Missing first page')
      return { x: box.x + box.width / 4, y: box.y + box.height / 3, width: box.width }
    }
    const before = await measure()
    await page.mouse.dblclick(before.x, before.y)
    await button('Reset zoom, 150%').waitFor()
    const after = await measure()
    expect(after.width / before.width).toBeCloseTo(1.5, 2)
    expect(Math.abs(before.x - after.x)).toBeLessThan(2)
    expect(Math.abs(before.y - after.y)).toBeLessThan(2)
    const number = region.getByRole('spinbutton', { name: 'Page number' })
    await number.fill('3')
    await number.press('Enter')
    await region.getByRole('alert').filter({ hasText: /1.*2/ }).waitFor()
    expect(await image(1).count()).toBe(1)
    await number.fill('2')
    await number.press('Enter')
    await image(2).waitFor()
    await button('Back in PDF').click()
    await button('Reset zoom, 150%').waitFor()
    const restored = await measure()
    expect(Math.abs(restored.x - after.x)).toBeLessThan(1)
    expect(Math.abs(restored.y - after.y)).toBeLessThan(1)
    await button('Forward in PDF').click()
    await image(2).waitFor()
    await button('Back in PDF').click()
    await button('Reset zoom, 150%').click()
    expect(await button('Forward in PDF').isDisabled()).toBe(true)
    expect((await reader.read(id, { what: 'outline' }))['revision']).toBe(0)
  } finally {
    await site.close()
  }
}, 240_000)
