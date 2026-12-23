import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { agentOf, idIn, joins, numberIn, type Caller } from '../server/test-office.ts'
import { ChatApp } from './chat-app.ts'
import { toCell, until } from './hands.ts'
import { Site } from './site.ts'

const sheet = 'West & East',
  place = "'West & East'!J402"

describe('MCP chat links in the full editor', () => {
  let site: Site, owner: Caller, chat: ChatApp

  beforeAll(async () => {
    site = await Site.open()
    owner = (await site.found()).boss
    chat = await ChatApp.connect(site, await agentOf(owner))
  }, 240_000)
  afterAll(async () => {
    await chat.close()
    await site.close()
  })

  const link = async () => {
    const id = idIn(await owner.do('create', { type: 'spreadsheet', title: 'Regional totals' }))
    await owner.edit(id, [
      { edit: 'addSheet', name: sheet, position: 2 },
      { edit: 'setCells', at: place, values: [['Earlier forecast']] },
    ])
    const shown = await chat.show({ id, place })
    try {
      await shown.firstPicture()
      expect(await shown.view.getByRole('gridcell', { selected: true, name: 'J402 Earlier forecast' }).count()).toBe(1)
      await shown.view.getByRole('button', { name: 'Open in Agent Office' }).click()
      await until(() => Promise.resolve(shown.opened.length), 1)
      const url = new URL(shown.opened[0] ?? '')
      expect([url.origin, url.pathname, url.searchParams.get('place')]).toEqual([site.address, '/files/' + id, place])
      return { id, path: url.pathname + url.search }
    } finally {
      await shown.context.close()
    }
  }

  it('U02 follows an old chat link to the exact cell and current value on a quoted sheet [cap:ACTION-OPEN]', async () => {
    const { id, path } = await link()
    const revision = numberIn(await owner.edit(id, [{ edit: 'setCells', at: place, values: [['Updated forecast']] }]))
    const { page, context } = await site.as(owner, path)
    try {
      await page.getByRole('grid').waitFor()
      await until(() => page.getByLabel('Go to a cell or a name').inputValue(), 'J402')
      expect(await page.getByRole('tab', { selected: true }).innerText()).toBe(sheet)
      expect(await page.getByRole('gridcell', { selected: true }).innerText()).toBe('Updated forecast')
      expect(numberIn(await owner.read(id))).toBe(revision)
    } finally {
      await context.close()
    }
  }, 60_000)

  it('U02 identifies the linked hidden sheet while navigating without unhiding it [cap:ACTION-OPEN]', async () => {
    const { id, path } = await link()
    const revision = numberIn(await owner.edit(id, [{ edit: 'setSheetView', sheet, hidden: true }]))
    const { page, context } = await site.as(owner, path)
    try {
      await page.getByRole('grid').waitFor()
      await until(() => page.getByLabel('Go to a cell or a name').inputValue(), 'J402')
      expect(await page.getByRole('gridcell', { selected: true }).innerText()).toBe('Earlier forecast')
      const tab = page.getByRole('tab', { selected: true })
      expect(await tab.innerText()).toBe('West & East (hidden)')
      await toCell(page, 'J403')
      expect(await tab.innerText()).toBe('West & East (hidden)')
      await page.getByRole('tab', { name: 'Sheet1' }).click()
      expect(await page.getByRole('tab').allInnerTexts()).toEqual(['Sheet1'])
      expect(numberIn(await owner.read(id))).toBe(revision)
    } finally {
      await context.close()
    }
  }, 60_000)

  it('U02 explains a deleted chat target without selecting the same cell on another sheet [cap:ACTION-OPEN]', async () => {
    const { id, path } = await link()
    await owner.edit(id, [{ edit: 'deleteSheet', sheet }])
    const { page, context } = await site.as(owner, path)
    try {
      await page.getByRole('grid').waitFor()
      expect(await page.getByRole('status').allInnerTexts()).toContain('That place is not in the file any more')
      expect(await page.getByLabel('Go to a cell or a name').inputValue()).toBe('A1')
      expect(await page.getByRole('tab').allInnerTexts()).toEqual(['Sheet1'])
    } finally {
      await context.close()
    }
  }, 60_000)

  it('U02 refuses a forwarded chat link without revealing the workbook [cap:ACTION-OPEN]', async () => {
    const { path } = await link()
    const other = await joins(site.office, site.acme, 'colleague')
    const { page, context } = await site.as(other, path)
    try {
      await page.getByText('This file cannot be opened').or(page.getByRole('grid')).first().waitFor()
      expect(await page.getByText('This file cannot be opened').count()).toBe(1)
      expect(await page.getByRole('grid').count()).toBe(0)
      expect(await page.locator('body').innerText()).not.toMatch(/Regional totals|Earlier forecast/)
    } finally {
      await context.close()
    }
  }, 60_000)
})
