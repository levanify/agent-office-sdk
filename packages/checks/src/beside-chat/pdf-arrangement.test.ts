import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { placedPdf } from '../server/placed-pdf.cases.ts'
import { sent } from '../server/changed-in-office.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 arranges PDF pages from the keyboard and verifies changes with another viewer [cap:PD-20] [cap:PD-21] [cap:PD-22] [cap:CMD-PDF-DELETE-PAGES] [cap:CMD-PDF-MOVE-PAGES] [cap:CMD-PDF-ROTATE-PAGES]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit pdf rotatePages': '2026-12-22',
        'edit pdf movePages': '2026-12-22',
        'edit pdf deletePages': '2026-12-22',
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
    await page.getByLabel('Clockwise orientation').selectOption('180')
    await button('Apply rotation').press('Enter')
    const read = async () => (await team.boss.read(id, { what: 'outline' }))['revision']
    await until(read, 1)
    const shown = page.getByRole('img', { name: 'PDF page 1 of 2' })
    await until(
      () =>
        shown.evaluate((image) => (image instanceof HTMLImageElement ? [image.naturalWidth, image.naturalHeight] : [])),
      [400, 200],
    )
    const rotated = await shown.getAttribute('src')
    expect(rotated === src).toBe(false)
    await until(() => first.getAttribute('src'), rotated)
    await inspect()
    expect(await page.getByRole('checkbox', { name: /Page 1 · 180° · 3 0 R/ }).isChecked()).toBe(true)
    await page.getByLabel('Move before').selectOption('')
    await button('Move pages').press('Enter')
    await until(read, 2)
    await until(async () => (await shown.getAttribute('src')) !== rotated, true)
    await until(() => first.getAttribute('src'), await shown.getAttribute('src'))
    await inspect()
    expect(await page.getByRole('checkbox', { name: /Page 1 · 0° · 4 0 R/ }).isChecked()).toBe(true)
    await page.getByText('No incoming references').first().waitFor()
    await button('Remove pages').press('Enter')
    await button('Confirm removal').press('Enter')
    await other.page.getByRole('img', { name: 'PDF page 1 of 1' }).waitFor()
    await other.page.reload()
    await openTools(other.page)
    await other.page.getByRole('img', { name: 'PDF page 1 of 1' }).waitFor()
    await page.getByRole('img', { name: 'PDF page 1 of 1' }).waitFor()
    await button('Undo').click()
    await first.waitFor()
    await until(read, 4)
    await button('Undo').click()
    await until(read, 5)
    await button('Undo').click()
    await until(read, 6)
    await until(() => first.getAttribute('src'), src)
    await page.reload()
    await openTools(page)
    const restored = page.getByRole('img', { name: 'PDF page 1 of 2' })
    await until(() => restored.getAttribute('src'), src)
    expect(await button('Undo').isDisabled()).toBe(true)
  } finally {
    await site.close()
  }
}, 240_000)
