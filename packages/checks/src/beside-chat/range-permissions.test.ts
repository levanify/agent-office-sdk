import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { cellsIn, sheetWith } from '../server/changed-in-office.ts'
import { joins, type Caller } from '../server/test-office.ts'
import { toCell, until } from './hands.ts'
import { Site } from './site.ts'

async function rules(page: Page) {
  await page.getByRole('grid').waitFor()
  await toCell(page, 'B1')
  await page.getByRole('button', { name: 'Data', exact: true }).click()
  await page.getByRole('menuitem', { name: 'Protect this sheet' }).click()
  await page.getByRole('button', { name: 'Protect', exact: true }).waitFor()
  return page.getByRole('button', { name: 'Manage range access', exact: true })
}

it('P10 S18 manages a range as the signed-in owner and writes as the invited editor after reload [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet protectSheet': '2026-12-21', 'edit spreadsheet setCells': '2026-12-21' },
      able: {},
    },
  })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const editor = await joins(site.office, team, 'clara', 'editor')
    const id = await sheetWith(boss, 'Permission check', [[1, 2]], shared)
    const path = '/files/' + id
    const { page } = await site.as(boss, path, { width: 1600, height: 960 })
    const access = async (who: Caller) =>
      Schema.decodeUnknownSync(
        Schema.Struct({
          cells: Schema.Array(Schema.Array(Schema.Struct({ rangeAccess: Schema.optional(Schema.String) }))),
        }),
      )(await who.read(id, { place: 'Sheet1!B1' })).cells[0]?.[0]?.rangeAccess ?? 'open'
    const open = async () => {
      const manage = await rules(page)
      expect(await manage.count()).toBe(1)
      await manage.click()
      const selected = page.getByLabel('Restricted cells', { exact: true })
      await selected.waitFor()
      expect(await selected.inputValue()).toBe('B1')
      return page.getByRole('checkbox', { name: /clara/i })
    }
    const member = await open()
    await member.check()
    const save = page.getByRole('button', { name: 'Save range rule' })
    await save.click()
    await until(() => access(editor), 'allowed')
    expect(await access(boss)).toBe('denied')
    await page.reload()
    expect(await (await open()).isChecked()).toBe(true)
    const other = (await site.as(editor, path, { width: 1600, height: 960 })).page
    expect(await (await rules(other)).count()).toBe(0)
    await other.getByRole('button', { name: 'Cancel', exact: true }).click()
    await toCell(other, 'B1')
    await other.keyboard.type('42')
    await other.keyboard.press('Enter')
    await until(() => cellsIn(boss, id, 'Sheet1!B1'), [[42]])
    await member.uncheck()
    await save.click()
    await until(() => access(editor), 'denied')
    expect(await editor.tryEdit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[9]] }])).toHaveProperty(
      'refused',
      'not_allowed',
    )
    await page.reload()
    expect(await (await open()).isChecked()).toBe(false)
    await page.getByRole('button', { name: 'Remove range rule' }).click()
    await until(() => access(editor), 'open')
    expect(await cellsIn(boss, id, 'Sheet1!B1')).toEqual([[42]])
  } finally {
    await site.close()
  }
}, 120000)
