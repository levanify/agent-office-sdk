import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, good, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { placedPdf } from '../server/placed-pdf.cases.ts'
import { openTools, settled, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 selects a turned PDF image by its displayed corners, rotates it and undoes the change with another viewer open [cap:PD-16] [cap:CMD-PDF-IMAGE-ROTATION]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: { ...current, announced: { ...current.announced, 'edit pdf imageRotation': '2026-12-22' } },
  })
  try {
    const team = await company(site.office, 'album')
    const reader = await joins(site.office, team, 'reader', 'viewer')
    const uploaded = await team.boss.send('create', {
      type: 'pdf',
      title: 'Album',
      from: await sent(team.boss, 'Album.pdf', placedPdf()),
      in: team.shared,
      changeId: team.boss.changeId(),
    })
    expect(uploaded).toMatchObject({ status: 'done' })
    const id = idIn(good(uploaded))
    const { page } = await site.as(team.boss, '/files/' + id, { width: 1050, height: 900 })
    await openTools(page)
    const other = await site.as(reader, '/files/' + id, { width: 600, height: 800 })
    await openTools(other.page)
    const image = (tab: typeof page) => tab.getByRole('img', { name: 'PDF page 1 of 2', exact: true })
    const select = (tab: typeof page) => tab.getByRole('combobox', { name: 'PDF image' })
    const outline = () => page.locator('.pdf-art').first().getAttribute('transform')
    const click = async (x: number, y: number) => {
      await settled(page)
      const box = await image(page).boundingBox()
      if (box === null) throw Error('Expected displayed first page')
      await page.mouse.click(box.x + (box.width * x) / 100, box.y + (box.height * y) / 200)
    }
    const previous = await image(other.page).getAttribute('src')
    expect(previous).toContain('data:image/png')
    expect(await select(other.page).count()).toBe(0)
    await select(page).waitFor()
    await click(60, 90)
    await until(() => select(page).inputValue(), 'i_A')
    const upright = await outline()
    const angle = page.getByRole('spinbutton', { name: 'Image angle' })
    await angle.fill('90')
    await page.getByRole('button', { name: 'Rotate image', exact: true }).click()
    await until(async () => (await team.boss.read(id, { what: 'outline' }))['revision'], 1)
    for (const tab of [other.page, page])
      await until(async () => (await image(tab).getAttribute('src')) !== previous, true)
    await until(async () => (await outline()) !== upright, true)
    await page.getByRole('button', { name: 'Zoom in', exact: true }).click()
    await page.getByRole('button', { name: /^Zoom, \d+%$/ }).waitFor()
    await click(40, 70)
    await until(() => select(page).inputValue(), 'i_A')
    expect(await angle.inputValue()).toBe('90')
    await click(60, 90)
    await until(() => select(page).inputValue(), '')
    await select(page).selectOption('i_A')
    expect(await angle.inputValue()).toBe('90')
    await page.getByRole('button', { name: 'Undo', exact: true }).click()
    await until(async () => (await team.boss.read(id, { what: 'outline' }))['revision'], 2)
    await until(() => image(other.page).getAttribute('src'), previous)
    await page.reload()
    await openTools(page)
    await select(page).selectOption('i_A')
    expect(await angle.inputValue()).toBe('0')
  } finally {
    await site.close()
  }
}, 240_000)
