import { ownList } from '@office/server'
import type { Locator, Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const logo = {
  name: 'Pear.png',
  mimeType: 'image/png',
  buffer: Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR4nGO4ISICRwzIHABuOggBlggyWgAAAABJRU5ErkJggg==',
    'base64',
  ),
}
const lineHeight = 34
const button = (page: Page | Locator, name: string) => page.getByRole('button', { name, exact: true })
const entry = (page: Page, name: string) => page.getByRole('menuitem', { name, exact: true })
const boxes = (page: Page) =>
  page
    .locator('input[type=file]')
    .evaluateAll((all) => all.filter((one) => one.checkVisibility({ opacityProperty: true })).length)
const picks = async (page: Page, press: () => Promise<void>) => {
  const [chooser] = await Promise.all([page.waitForEvent('filechooser', { timeout: 10_000 }), press()])
  return chooser
}

it('U10 keeps the Sheets toolbar on one line and adds a picture from its Insert menu with the keyboard [cap:WORK-K2]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Products', [['Pear'], ['Apple']], shared)
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    await page.getByRole('grid').waitFor()
    await saved(page)
    const bar = page.getByRole('toolbar', { name: 'Formatting', exact: true })
    const lines: number[] = []
    for (const width of [1440, 1280]) {
      await page.setViewportSize({ width, height: 900 })
      lines.push(Math.round(((await bar.boundingBox())?.height ?? 0) / lineHeight))
    }
    expect({ lines, boxes: await boxes(page) }).toEqual({ lines: [1, 1], boxes: 0 })

    await toCell(page, 'B2')
    const chosen = async (name: string) => {
      await button(bar, 'Insert and delete').press('Enter')
      const chooser = await picks(page, () => entry(page, name).press('Enter'))
      expect(await entry(page, name).isVisible()).toBe(false)
      await chooser.setFiles(logo)
    }
    await chosen('Add picture')
    await until(async () => JSON.stringify(await boss.read(id, { what: 'outline' })).includes('Picture 1'), true)
    await saved(page)
    await toCell(page, 'B2')
    await chosen('Add picture in cell')
    await until(async () => JSON.stringify(await boss.read(id, { place: 'Sheet1!B2' })).includes('"picture"'), true)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)

it('U10 asks for a file with our own button in a document, a deck and a sheet, never with the box of the browser [cap:WORK-K2]', async () => {
  const list = await ownList(),
    announced = {
      ...list.announced,
      'edit deck setBackground': '2026-12-20',
      'edit deck setMedia': '2026-12-20',
      'edit deck setObject': '2026-12-20',
    }
  const site = await Site.open({ announced: { ...list, announced } })
  try {
    const { boss, shared } = await site.found()
    const text = idIn(await boss.do('create', { type: 'document', title: 'Letter', in: shared }))
    await boss.edit(text, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Dear reader' }] }])
    const deck = idIn(await boss.do('create', { type: 'deck', title: 'Plan', in: shared }))
    await boss.edit(deck, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const { page } = await site.as(boss, '/files/' + text, { width: 1440, height: 900 })
    await button(page, 'Layout').click()
    await entry(page, 'Header, footer and page numbers').click()
    await page.getByRole('region', { name: 'Watermark', exact: true }).waitFor()
    expect(await boxes(page)).toBe(0)
    await picks(page, () => button(page, 'Picture watermark').press('Enter'))
    await button(page, 'Insert').click()
    await entry(page, 'Picture').click()
    const asked = page.getByRole('dialog').getByRole('button', { name: /^Choose a picture/ })
    await asked.waitFor()
    expect(await boxes(page)).toBe(0)
    await picks(page, () => asked.press('Enter'))

    await page.goto(site.address + '/files/' + deck)
    await page.getByRole('button', { name: /^Format \(/ }).click()
    await button(page, 'Picture as background').waitFor()
    expect(await boxes(page)).toBe(0)
    for (const name of [
      'Embed a file',
      'Picture as background',
      'Add audio',
      'Choose video poster',
      'Add video',
    ]) {
      expect(await button(page, name).isEnabled({ timeout: 10_000 }), name).toBe(true)
      await picks(page, () => button(page, name).press('Enter'))
    }
  } finally {
    await site.close()
  }
}, 120_000)
