import { join } from 'node:path'
import { isRefusal } from '@office/core'
import { startServer, type Office } from '@office/server'
import { chromium, type BrowserContext } from 'playwright-core'
import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { company, idIn, makePlace } from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { guest } from './recovery-guest.ts'
import { freePort } from './site.ts'

it('E05 handles an independent cell and a paragraph collision after full browser restarts [cap:SH-67] [cap:DO-63]', async () => {
  const place = await makePlace()
  let office: Office | undefined
  try {
    const port = await freePort(),
      address = 'http://localhost:' + port
    const started = await startServer({
      address,
      port,
      host: '127.0.0.1',
      files: join(place.folder, 'files'),
      appFolder: await builtPage('app', guest),
      database: { owner: place.database.owner, password: place.database.password },
      tell: () => undefined,
    })
    office = started.office
    const { boss, shared } = await company(office, 'acme')
    const workbook = await sheetWith(boss, 'Costs', [[10, 20]], shared)
    const memo = idIn(await boss.do('create', { type: 'document', title: 'Note', in: shared }))
    await boss.edit(memo, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Start' }] }])
    const launch = async (read: (context: BrowserContext) => Promise<void>) => {
      const context = await chromium.launchPersistentContext(join(place.folder, 'profile'), {
        channel: 'chrome',
        headless: true,
      })
      try {
        await context.addCookies([{ name: 'office', value: boss.key, url: address }])
        await read(context)
      } finally {
        await context.close()
      }
    }
    const open = async (context: BrowserContext, id: string) => {
      const page = await context.newPage()
      await page.goto(address + '/files/' + id)
      await (id === workbook ? page.getByRole('grid') : page.locator('.ao-doc-desk')).waitFor()
      return page
    }
    await launch(async (context) => {
      const sheet = await open(context, workbook)
      await saved(sheet)
      const doc = await open(context, memo)
      await saved(doc)
      await context.setOffline(true)
      await sheet.bringToFront()
      await toCell(sheet, 'A1')
      await sheet.keyboard.type('77')
      await sheet.keyboard.press('Enter')
      await sheet.getByText('Pending changes saved on this device', { exact: true }).waitFor()
      await doc.bringToFront()
      await doc.locator('.ao-doc-desk').click({ position: { x: 300, y: 200 } })
      await doc.keyboard.press('ControlOrMeta+Home')
      await doc.keyboard.type('Pending ')
      await doc.keyboard.press('ArrowRight')
      await doc.getByText('Pending changes saved on this device', { exact: true }).waitFor()
    })
    expect(await cellsOf(boss, workbook, 'Sheet1!A1:B1')).toEqual([[10, 20]])
    const paragraph = async () => (await boss.read(memo, { place: 'paragraph 1' }))['text']
    expect(await paragraph()).toMatchObject([{ text: 'Start' }])
    await boss.edit(workbook, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[88]] }])
    const colleagueWrites = async () => {
      const answer = await boss.tryEdit(memo, [{ edit: 'setText', at: 'paragraph 1', text: 'Remote' }])
      return isRefusal(answer) ? answer.refused : 'written'
    }
    await expect.poll(colleagueWrites, { interval: 500, timeout: 20_000 }).toBe('written')
    await launch(async (context) => {
      const page = await open(context, workbook)
      await until(() => cellsOf(boss, workbook, 'Sheet1!A1:B1'), [[77, 88]])
      await saved(page)
      const doc = await open(context, memo)
      await doc.getByRole('alert', { name: 'This was not saved' }).waitFor()
      expect(await paragraph()).toMatchObject([{ text: 'Remote' }])
    })
    const revision = (await boss.read(workbook))['revision']
    await launch(async (context) => {
      const doc = await open(context, memo)
      const review = doc.getByRole('alert', { name: 'This was not saved' })
      await review.getByRole('button', { name: 'Leave it out' }).click()
      await review.waitFor({ state: 'hidden' })
      await saved(doc)
      expect(await paragraph()).toMatchObject([{ text: 'Remote' }])
      const sheet = await open(context, workbook)
      await saved(sheet)
      expect((await boss.read(workbook))['revision']).toBe(revision)
      expect(await cellsOf(boss, workbook, 'Sheet1!A1:B1')).toEqual([[77, 88]])
    })
  } finally {
    try {
      await office?.close()
    } finally {
      await place.drop()
    }
  }
}, 120000)
