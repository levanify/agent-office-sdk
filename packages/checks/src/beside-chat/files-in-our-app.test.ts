import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Page } from 'playwright-core'
import { agentOf, emailOf, good, idIn, joins, type Caller, type Company } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const pageOf = (n: number): string => `${n + 3} 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 300 400] >> endobj\n`
const filing = (pages: number): Uint8Array => new TextEncoder().encode(`%PDF-1.4\n1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n2 0 obj << /Type /Pages /Kids [${Array.from({ length: pages }, (_, n) => `${n + 3} 0 R`).join(' ')}] /Count ${pages} >> endobj\n${Array.from({ length: pages }, (_, n) => pageOf(n)).join('')}trailer << /Root 1 0 R >>\n%%EOF`)
describe('working in a file in our own app', () => {
  let site: Site, acme: Company, boss: Caller, ben: Caller
  const model = async (title: string, who = boss): Promise<string> => { const id = idIn(await who.do('create', { type: 'spreadsheet', title, in: acme.shared })); await who.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Revenue', 60], ['Costs', 20]] }]); return id }
  const opens = async (who: Caller, id: string) => { const made = await site.as(who, `/files/${id}`); await made.page.getByRole('grid').waitFor(); await made.page.getByRole('status').filter({ hasText: /Saved|You can look/ }).waitFor(); return made }
  const asks = (page: Page, title: string | RegExp) => page.getByRole('dialog').filter({ has: page.getByRole('heading', { name: title }) })
  beforeAll(async () => {
    site = await Site.open()
    acme = await site.found()
    boss = acme.boss
    ben = await joins(site.office, acme, 'ben', 'editor')
  }, 90_000)
  afterAll(async () => { await site.close() })

  it('L09 opens the filing behind a number beside the file, at the cited page', async () => {
    const id = await model('Cited'), bytes = filing(12), sent = await boss.do('upload', { name: 'Annual report.pdf', size: bytes.length })
    await fetch(idIn(sent, 'url'), { method: 'PUT', body: Buffer.from(bytes), headers: { 'content-type': 'application/octet-stream' } })
    await boss.edit(id, [{ edit: 'citeSource', at: 'Sheet1!B1', upload: idIn(sent, 'uploadId'), page: 7, quote: '60' }])
    const { page, context, problems } = await opens(boss, id), source = page.getByRole('complementary', { name: 'Source', exact: true })
    await toCell(page, 'B1')
    await page.getByRole('button', { name: 'Sources' }).click()
    await page.getByRole('button', { name: 'Open page 7' }).click()
    await source.getByText('Page 7 of 12').waitFor()
    await source.getByText('Annual report.pdf').waitFor()
    expect(await source.locator('iframe').getAttribute('src')).toMatch(/^blob:.*#page=7$/)
    await page.getByRole('grid').waitFor()
    await source.getByRole('button', { name: 'Close' }).click()
    expect(await source.count()).toBe(0)
    expect(problems.filter((problem) => !problem.includes('401'))).toEqual([])
    await context.close()
  })
  it('U08 asks what to do with words that could not be saved, and "Type it again" saves them', async () => {
    const id = await model('Typed again'), { page, context } = await opens(ben, id)
    await context.setOffline(true)
    await toCell(page, 'B1')
    await page.keyboard.type('75')
    await page.keyboard.press('Enter')
    await page.getByText('Offline').first().waitFor()
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[61]] }])
    await context.setOffline(false)
    const lost = asks(page, 'This was not saved')
    await lost.waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!B1')).toEqual([[61]])
    await lost.getByRole('button', { name: 'Type it again' }).click()
    await saved(page)
    expect(await cellsOf(boss, id, 'Sheet1!B1')).toEqual([[75]])
    await context.close()
  })
  it('L01 P04 asks the person before an edit shows numbers to somebody who could not see them', async () => {
    const hidden = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Salaries' })), open = await model('Open to Ben')
    await boss.edit(hidden, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[900]] }])
    const { page, context } = await opens(boss, open), links = async (): Promise<void> => {
      await toCell(page, 'D1')
      await page.getByRole('button', { name: 'Insert and delete' }).click()
      await page.getByRole('menuitem', { name: 'Number from another file' }).click()
      const question = asks(page, 'Take numbers from another file')
      await question.getByLabel('Find a spreadsheet').fill('Salaries')
      await question.getByRole('button', { name: 'Find' }).click()
      await question.getByRole('combobox', { name: 'Spreadsheet' }).waitFor()
      await question.getByLabel('Its cells').fill('Sheet1!A1')
      await question.getByRole('button', { name: 'Link', exact: true }).click()
    }
    await links()
    await page.getByRole('button', { name: 'No, leave it' }).click()
    expect(await cellsOf(ben, open, 'Sheet1!D1')).toEqual([[null]])
    await links()
    await page.getByRole('button', { name: 'Yes, go ahead' }).click()
    await until(() => cellsOf(ben, open, 'Sheet1!D1'), [[900]])
    await context.close()
  })
  it('C05 shows a clash with every side, and puts the draft in after the person has chosen', async () => {
    const id = await model('Reviewed'), agent = await agentOf(boss), draft = idIn(await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[70]] }], { draft: 'new' }), 'draft')
    await ben.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[65]] }])
    await boss.send('merge', { id, draft, baseRevision: 2, changeId: boss.changeId() })
    const { page, context } = await site.as(boss, `/review/${id}?draft=${draft}`), clash = page.locator('.ao-clashes > li').first()
    await clash.getByText('When the draft began').waitFor()
    const words = await clash.innerText()
    for (const part of ['Sheet1!B1', '60', '65', '70', 'Changed in the file by ben']) expect(words).toContain(part)
    expect(await page.getByRole('button', { name: 'Put the draft in' }).isDisabled()).toBe(true)
    await clash.getByRole('button', { name: /In the draft/ }).click()
    await page.getByText('Every place is decided').waitFor()
    await page.getByRole('button', { name: 'Put the draft in' }).click()
    await page.getByRole('grid').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!B1')).toEqual([[70]])
    await context.close()
  })
  it('P02 lets a person who may only look see everything, and offers no way to change it', async () => {
    const eve = await joins(site.office, acme, 'eve'), id = await model('Only to look at')
    good(await boss.approve(await boss.send('share', { id, change: { kind: 'give', to: emailOf(acme, 'eve'), role: 'viewer' }, changeId: boss.changeId() })))
    const { page, context } = await opens(eve, id)
    for (const name of ['Share', 'History', /^Comments/]) expect(await page.getByRole('button', { name, exact: true }).count()).toBe(0)
    await toCell(page, 'B1')
    await page.keyboard.type('5')
    await page.keyboard.press('Enter')
    expect(await page.getByRole('status').filter({ hasText: 'You can look' }).count()).toBe(1)
    expect(await page.getByRole('dialog').count()).toBe(0)
    expect(await cellsOf(boss, id, 'Sheet1!B1')).toEqual([[60]])
    await context.close()
  })
})
