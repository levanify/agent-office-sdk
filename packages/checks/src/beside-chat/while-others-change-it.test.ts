import { readFile } from 'node:fs/promises'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Page } from 'playwright-core'
import { emailOf, idIn, joins, type Caller, type Company } from '../server/test-office.ts'
import { model as value, slide } from '../server/working-agent.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const set = (at: string, value: string | number) => [{ edit: 'setCells', at: `Sheet1!${at}`, values: [[value]] }]
describe('what a person decides about a file while others change it', () => {
  let site: Site, acme: Company, boss: Caller, ben: Caller
  const model = async (title: string): Promise<string> => { const id = idIn(await boss.do('create', { type: 'spreadsheet', title, in: acme.shared })); await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Revenue', 60], ['Costs', 20]] }]); return id }
  const opens = async (who: Caller, id: string) => { const made = await site.as(who, `/files/${id}`); await made.page.getByRole('grid').waitFor(); await made.page.getByRole('status').filter({ hasText: /Saved|You can look/ }).waitFor(); return made }
  const gives = async (id: string, name: string, role: string): Promise<void> => { await boss.approve(await boss.send('share', { id, change: { kind: 'give', to: emailOf(acme, name), role }, changeId: boss.changeId() })) }
  const panel = (page: Page, name: string) => page.getByRole('complementary', { name, exact: true })
  beforeAll(async () => {
    site = await Site.open()
    acme = await site.found()
    boss = acme.boss
    ben = await joins(site.office, acme, 'ben', 'editor')
  }, 240_000)
  afterAll(async () => { await site.close() })

  it('U01 P04 takes the whole file away when the access of a person ends, with its history and every open dialog', async () => {
    const id = await model('Private soon'), { page, context } = await opens(ben, id)
    await page.getByRole('button', { name: 'History' }).click()
    await panel(page, 'History').getByText(/Revenue|Sheet1/).first().waitFor()
    await page.getByRole('button', { name: 'Private soon', exact: true }).last().click()
    await page.getByRole('dialog').waitFor()
    await boss.approve(await boss.send('share', { id, change: { kind: 'restrict', on: true }, changeId: boss.changeId() }))
    await page.getByText('You cannot open this file any more').waitFor()
    expect([await page.getByRole('grid').count(), await panel(page, 'History').count(), await page.getByRole('dialog').count(), await page.getByText('Costs').count()]).toEqual([0, 0, 0, 0])
    await context.close()
  })
  it('U01 P02 takes away what only an editor may see when a person may only look from now on', async () => {
    const id = await model('Looked at')
    await boss.approve(await boss.send('share', { id, change: { kind: 'restrict', on: true }, changeId: boss.changeId() }))
    await gives(id, 'ben', 'editor')
    const { page, context } = await opens(ben, id)
    await page.getByRole('button', { name: 'History' }).click()
    await panel(page, 'History').waitFor()
    await gives(id, 'ben', 'viewer')
    await until(() => page.getByRole('button', { name: 'History' }).count(), 0)
    await page.getByRole('grid').waitFor()
    expect(await panel(page, 'History').count()).toBe(0)
    await context.close()
  })
  it('P03 keeps the words of a person who may only look from now on, and does not call them saved', async () => {
    const id = await model('Half typed')
    await boss.approve(await boss.send('share', { id, change: { kind: 'restrict', on: true }, changeId: boss.changeId() }))
    await gives(id, 'ben', 'editor')
    const { page, context } = await opens(ben, id), kept = page.getByRole('alert', { name: 'What you typed and was not saved' })
    await toCell(page, 'C1')
    await page.keyboard.type('half a thought')
    await page.getByText('Not saved yet').waitFor()
    await gives(id, 'ben', 'viewer')
    await kept.getByText('half a thought').waitFor()
    await boss.approve(await boss.do('share', { id, change: { kind: 'remove', from: emailOf(acme, 'ben') } }))
    await page.getByText('You cannot open this file any more').waitFor()
    await kept.getByRole('button', { name: 'Copy' }).click()
    await page.getByText('Copied what you typed').waitFor()
    expect(await page.evaluate(() => navigator.clipboard.readText())).toBe('half a thought')
    expect(await cellsOf(boss, id, 'Sheet1!C1')).toEqual([[null]])
    await kept.getByRole('button', { name: 'I do not need it' }).click()
    await until(() => kept.count(), 0)
    await context.close()
  })
  it('E09 does not go back over a change that came in while the person was asked', async () => {
    const id = await model('Gone back')
    await ben.edit(id, set('B1', 70))
    const { page, context } = await opens(boss, id), history = panel(page, 'History')
    await page.getByRole('button', { name: 'History' }).click()
    await history.getByRole('button', { name: /^More for/ }).nth(1).click()
    await page.getByRole('menuitem', { name: 'Go back to this version' }).click()
    await page.getByRole('heading', { name: 'Go back to version 1?' }).waitFor()
    await ben.edit(id, set('B2', 25))
    await page.getByRole('heading', { name: 'The file has changed while you were looking' }).waitFor()
    expect(await page.getByRole('button', { name: 'Go back', exact: true }).count()).toBe(0)
    await page.getByRole('button', { name: 'See what changed' }).click()
    await panel(page, 'What changed').getByText('25').first().waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!B1:B2')).toEqual([[70], [25]])
    await context.close()
  })
  it('E09 compares with the current version again after the file has moved on', async () => {
    const id = await model('Compared'), { page, context } = await opens(boss, id), now = panel(page, 'What changed')
    await ben.edit(id, set('B1', 61))
    const compare = async (): Promise<void> => {
      await panel(page, 'History').getByRole('button', { name: /^More for/ }).last().click()
      await page.getByRole('menuitem', { name: 'Compare with the current version' }).click()
    }
    await page.getByRole('button', { name: 'History' }).click()
    await panel(page, 'History').getByRole('button', { name: /^More for/ }).nth(1).waitFor()
    await compare()
    await now.getByText('61').first().waitFor()
    await boss.edit(id, set('B1', 62))
    await now.getByText('62').first().waitFor()
    await now.getByRole('button', { name: 'Back to the history' }).click()
    await compare()
    await now.getByText('62').first().waitFor()
    expect(await now.getByText('61').count()).toBe(0)
    await context.close()
  })
  it('C05 puts in a draft that has more versions of its own than the file', async () => {
    const id = await model('Long draft'), draft = idIn(await boss.edit(id, set('B1', 70), { draft: 'new' }), 'draft')
    for (const place of ['C1', 'C2', 'C3']) await boss.edit(id, set(place, place), { draft })
    const { page, context } = await site.as(boss, `/review/${id}?draft=${draft}`)
    await page.getByRole('region', { name: 'What this draft changes' }).waitFor()
    await page.getByRole('button', { name: 'Put the draft in' }).click()
    await page.getByRole('grid').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!B1:B2')).toEqual([[70], [20]])
    await context.close()
  })
  it('F11 says before a download that numbers could not be checked', async () => {
    const source = await model('Closed source'), deck = idIn(await boss.do('create', { type: 'deck', title: 'With numbers', in: acme.shared }))
    await boss.edit(source, value)
    await boss.edit(deck, slide(source))
    await boss.approve(await boss.send('share', { id: source, change: { kind: 'restrict', on: true }, changeId: boss.changeId() }))
    const { page, context } = await site.as(ben, `/files/${deck}`)
    await page.getByRole('button', { name: 'Download' }).click()
    await page.getByRole('menuitem', { name: 'PDF' }).click()
    await page.getByRole('heading', { name: 'Some numbers in it could not be checked' }).waitFor()
    const file = page.waitForEvent('download')
    await page.getByRole('button', { name: 'Download it anyway' }).click()
    expect((await file).suggestedFilename()).toBe('With numbers.pdf')
    await context.close()
  })
  it('U05 downloads what was just typed, also when the cell is still open', async () => {
    const id = await model('Typed last'), { page, context } = await opens(ben, id)
    await toCell(page, 'C1')
    await page.keyboard.type('typed last')
    const file = page.waitForEvent('download')
    await page.getByRole('button', { name: 'Download' }).click()
    await page.getByRole('menuitem', { name: 'This sheet as CSV' }).click()
    expect(await readFile(await (await file).path(), 'utf8')).toContain('typed last')
    await saved(page)
    await context.close()
  })
})
