import { ownList } from '@office/server'
import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { mixedPdf } from '../server/mixed-pdf.cases.ts'
import { Caller, idIn } from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { Site } from './site.ts'

const chatPage = await builtPage('chat')
const setup = async () => {
  const list = await ownList(),
    edits = ['board addFrame', 'board renameFrame', 'records createTable']
  return Site.open({
    boardFrames: true,
    contactTables: true,
    pdfPages: true,
    announced: {
      ...list,
      announced: { ...list.announced, ...Object.fromEntries(edits.map((name) => ['edit ' + name, '2026-12-21'])) },
    },
  })
}
const button = (page: Page, name: string) => page.getByRole('button', { name, exact: true })
const menuitem = (page: Page, name: string) => page.getByRole('menuitem', { name, exact: true })
const heard = (page: Page, role: 'menuitem' | 'button', name: string, description: string) =>
  page.getByRole(role, { name, exact: true, description })
const meaning =
  /Preview means you can use it now, but it may change without our compatibility promise\. Do not keep important files in it yet/

it('U01 U10 marks a preview kind where a person makes, finds and opens it, and leaves Office files alone [cap:WORK-K2]', async () => {
  const site = await setup()
  try {
    const { boss, shared } = await site.found()
    const { page, problems } = await site.as(boss, '/folders/' + shared)
    await button(page, 'New').first().click()
    for (const name of ['Board', 'Contact tables']) {
      await menuitem(page, name).waitFor()
      expect(await heard(page, 'menuitem', name, 'Preview').count()).toBe(1)
      expect(await menuitem(page, name).getByText('Preview', { exact: true }).isVisible()).toBe(true)
    }
    for (const name of ['Spreadsheet', 'Deck', 'Document']) expect(await menuitem(page, name).innerText()).toBe(name)

    await menuitem(page, 'Board').click()
    const dialog = page.getByRole('dialog', { name: 'New board' })
    await dialog.getByRole('textbox', { name: 'Name', description: /^Boards are in preview/ }).waitFor()
    expect(await dialog.innerText()).toMatch(meaning)
    await dialog.getByLabel('Name', { exact: true }).fill('Planning')
    await dialog.getByRole('button', { name: 'Create', exact: true }).click()
    const label = button(page, 'Preview: what this means')
    await label.click()
    const notice = page.getByRole('note')
    expect(await notice.innerText()).toMatch(/^Boards are in preview/)
    expect(await notice.innerText()).toMatch(meaning)
    await page.keyboard.press('Escape')
    await notice.waitFor({ state: 'hidden' })

    const book = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Budget', in: shared }))
    await page.goto(site.address + '/folders/' + shared)
    await heard(page, 'button', 'Planning', 'Board, preview').waitFor()
    expect(await button(page, 'Planning').innerText()).toMatch(/^Planning\s+Preview$/)
    await heard(page, 'button', 'Budget', 'Spreadsheet').waitFor()
    expect(await button(page, 'Budget').innerText()).toBe('Budget')

    await button(page, 'New').first().click()
    const [chooser] = await Promise.all([page.waitForEvent('filechooser'), menuitem(page, 'Upload files').click()])
    await chooser.setFiles({ name: 'Filing.pdf', mimeType: 'application/pdf', buffer: Buffer.from(mixedPdf()) })
    await label.click()
    expect(await notice.innerText()).toMatch(/PDF editing is in preview/)
    expect(await notice.innerText()).toContain('342 opened, and none of those could be displayed, searched or edited')

    await page.goto(site.address + '/files/' + book)
    await button(page, 'Download').waitFor()
    expect(await label.count()).toBe(0)
    const search = page.getByRole('searchbox', { name: 'Search everything' }).first()
    await search.fill('Planning')
    await search.press('Enter')
    await heard(page, 'button', 'Planning', 'Preview').waitFor()
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 240_000)

it('U02 marks a preview kind on the card that a chat shows [cap:WORK-K2]', async () => {
  const site = await setup()
  try {
    await site.found()
    const address = await site.chat(chatPage, undefined, () => {
      const text = JSON.stringify({ reply: 'Renamed', changes: [{ index: 0, value: 'Approved' }] })
      return Promise.resolve(
        Response.json({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text }] }] }),
      )
    })
    const token = await fetch(address + '/office-token', { method: 'POST', headers: { origin: address } })
    const boss = new Caller(site.office, await token.text())
    const file = idIn(await boss.do('create', { type: 'board', title: 'Workgroup' }))
    await boss.edit(file, [{ edit: 'addFrame', x: 0, y: 0, width: 130, height: 80, clip: true, label: 'Draft' }])
    const { page, problems } = await site.window({ width: 1600, height: 920 })
    await page.goto(address)
    const search = page.getByRole('searchbox', { name: 'Search everything' }).first()
    await search.fill('Workgroup')
    await search.press('Enter')
    await page.locator('.ao-found-file').getByText('Workgroup', { exact: true }).click()
    await page.getByLabel('Choose a frame').selectOption({ label: 'Draft' })
    await page.getByLabel('Selection access').selectOption('edit')
    await page.getByLabel('Message').fill('Rename this frame to Approved')
    await button(page, 'Send').click()
    const card = page.getByLabel('Chat').getByRole('button', { name: /Workgroup/ })
    await card.waitFor({ timeout: 15_000 })
    expect(await card.getByText('Preview', { exact: true }).isVisible()).toBe(true)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 240_000)
