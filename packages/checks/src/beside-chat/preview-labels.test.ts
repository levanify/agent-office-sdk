import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { mixedPdf } from '../server/mixed-pdf.cases.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'

const setup = () => Site.open({ pdfPages: true })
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
    for (const name of ['Spreadsheet', 'Deck', 'Document']) expect(await menuitem(page, name).innerText()).toBe(name)

    const label = button(page, 'Preview: what this means')
    const notice = page.getByRole('note')
    const book = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Budget', in: shared }))
    await page.goto(site.address + '/folders/' + shared)
    await heard(page, 'button', 'Budget', 'Spreadsheet').waitFor()
    expect(await button(page, 'Budget').innerText()).toBe('Budget')

    await button(page, 'New').first().click()
    const [chooser] = await Promise.all([page.waitForEvent('filechooser'), menuitem(page, 'Upload files').click()])
    await chooser.setFiles({ name: 'Filing.pdf', mimeType: 'application/pdf', buffer: Buffer.from(mixedPdf()) })
    await label.click()
    expect(await notice.innerText()).toMatch(/^PDF editing is in preview/)
    expect(await notice.innerText()).toMatch(meaning)
    expect(await notice.innerText()).toContain('400 ordinary PDFs, all opened and their first page was displayed')

    await page.keyboard.press('Escape')
    await notice.waitFor({ state: 'hidden' })
    await page.goto(site.address + '/folders/' + shared)
    await heard(page, 'button', 'Filing', 'PDF, preview').waitFor()
    expect(await button(page, 'Filing').innerText()).toMatch(/^Filing\s+Preview$/)

    await page.goto(site.address + '/files/' + book)
    await button(page, 'Download').waitFor()
    expect(await label.count()).toBe(0)
    const search = page.getByRole('searchbox', { name: 'Search everything' }).first()
    await search.fill('Filing')
    await search.press('Enter')
    await heard(page, 'button', 'Filing', 'Preview').waitFor()
    expect(problems.filter((problem) => !problem.includes('422'))).toEqual([])
  } finally {
    await site.close()
  }
}, 240_000)
