import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { whomOf, good, joins } from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { guest } from './recovery-guest.ts'
import { Site } from './site.ts'

it('E05 reconciles independent numeric edits after tab restart and removes the encrypted batch [cap:SH-67]', async () => {
  const site = await Site.open({ appFolder: await builtPage('app', guest) })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Independent costs', [[10, 20]], shared)
    const { page, context } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await context.setOffline(true)
    await toCell(page, 'A1')
    await page.keyboard.type('77')
    await page.keyboard.press('Enter')
    await page.getByText('Offline. 1 change is waiting to be saved', { exact: true }).first().waitFor()
    await page.getByText('Pending changes saved on this device', { exact: true }).waitFor()
    const inspect = async () => {
      const { origins } = await context.storageState({ indexedDB: true })
      const store = Schema.Struct({ name: Schema.String, records: Schema.Array(Schema.Unknown) })
      const host = Schema.decodeUnknownSync(
        Schema.Struct({ indexedDB: Schema.Array(Schema.Struct({ name: Schema.String, stores: Schema.Array(store) })) }),
      )(origins.find((o) => o.origin === site.address))
      return host.indexedDB.find((db) => db.name === 'office-edit-journal')?.stores.find((s) => s.name === 'pending')
        ?.records
    }
    const pending = await inspect()
    expect(pending).toHaveLength(1)
    expect(JSON.stringify(pending)).not.toMatch(/setCells|Type in A1|Sheet1|changeId|says/)
    await page.close()
    await context.setOffline(false)
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[88]] }])
    const other = await context.newPage()
    await other.goto(site.address + '/files/' + id)
    await other.getByRole('grid').waitFor()
    await until(() => cellsOf(boss, id, 'Sheet1!A1:B1'), [[77, 88]])
    await saved(other)
    expect(await inspect()).toEqual([])
    expect(await other.getByRole('alert', { name: 'This was not saved' }).count()).toBe(0)
    await context.close()
  } finally {
    await site.close()
  }
}, 120000)
it('P03 leaves private edits sealed after file access is revoked [cap:SH-67]', async () => {
  const site = await Site.open({ appFolder: await builtPage('app', guest) })
  try {
    const team = await site.found(),
      { boss } = team
    const member = await joins(site.office, team, 'ben')
    const id = await sheetWith(boss, 'Revoked', [[10]], team.shared)
    const address = whomOf(team, 'ben')
    good(await boss.approve(await boss.do('share', { id, change: { kind: 'give', to: address, role: 'editor' } })))
    const { page, context } = await site.as(member, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await context.setOffline(true)
    await toCell(page, 'A1')
    await page.keyboard.type('777')
    await page.keyboard.press('Enter')
    await page.getByText('Pending changes saved on this device', { exact: true }).waitFor()
    await page.close()
    await context.setOffline(false)
    good(await boss.approve(await boss.do('share', { id, change: { kind: 'remove', from: address } })))
    const next = await context.newPage()
    await next.goto(site.address + '/files/' + id)
    await next.getByText('This file cannot be opened', { exact: true }).waitFor()
    expect(await next.locator('html').getAttribute('data-consent')).toBeNull()
    expect(await next.getByRole('grid').count()).toBe(0)
    expect(await next.getByText('777', { exact: true }).count()).toBe(0)
    expect(await cellsOf(boss, id, 'Sheet1!A1')).toEqual([[10]])
    await context.close()
  } finally {
    await site.close()
  }
}, 120000)
