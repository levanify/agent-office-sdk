import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn, listIn } from '../server/test-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

it('S14 changes a formula, priority, stopping and number visibility in the conditional format editor [cap:SH-16] [cap:SH-17] [cap:SH-18] [cap:CMD-SPREADSHEET-SET-CONDITIONAL-FORMATS]', async () => {
  const announced = Object.fromEntries(
    ['setConditionalFormats', 'setCells'].map((name) => ['edit spreadsheet ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Indicators', in: shared }))
    await http.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [1, 4, -8],
          [2, 5, 0],
          [3, 6, 24],
        ],
      },
      {
        edit: 'setConditionalFormats',
        range: 'Sheet1!C1:C3',
        rules: [{ when: 'bar', colour: '#3366DD', valueShown: false }],
      },
      {
        edit: 'setConditionalFormats',
        range: 'Sheet1!B1:B3',
        rules: [
          { when: 'value', is: 'greaterThan', value: 0, look: { fill: '#771122' }, stop: true },
          { when: 'formula', formula: '=B1>$A1', look: { fill: '#119944', bold: true } },
        ],
      },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await page.setViewportSize({ width: 1440, height: 1000 })
    const status = async () => {
      const objects = listIn(
        await mcp.read(id, { what: 'object', place: 'Sheet1!@formats:B1' }),
        'objects',
        Schema.Struct({ text: Schema.String }),
      )
      const seen = Schema.decodeUnknownSync(
        Schema.Struct({ fill: Schema.String, matched: Schema.Array(Schema.String) }),
      )(JSON.parse(objects[0]?.text ?? '{}'))
      return [seen.fill, seen.matched.length]
    }
    const hidden = async () => {
      const objects = listIn(
        await http.read(id, { what: 'object', place: 'Sheet1!@formats:C1' }),
        'objects',
        Schema.Struct({ text: Schema.String }),
      )
      const seen = Schema.decodeUnknownSync(
        Schema.Struct({ valueHidden: Schema.Boolean, bar: Schema.Struct({ axis: Schema.Finite }) }),
      )(JSON.parse(objects[0]?.text ?? '{}'))
      return [seen.valueHidden, seen.bar.axis]
    }
    const panel = page.getByRole('complementary', { name: 'Conditional formats' })
    const open = async () => {
      await page.getByRole('grid').waitFor()
      await saved(page)
      await page.getByRole('button', { name: 'Data', exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: 'Conditional formats', exact: true }).click({ timeout: 8000 })
      await panel.waitFor({ timeout: 8000 })
    }
    await open()
    expect(await status()).toEqual(['#771122', 1])
    expect(await hidden()).toEqual([true, 0.25])
    const rules = panel.locator('.ao-rule')
    expect(await rules.count()).toBe(3)
    const choose = async (at: number, name = 'Change this rule') => {
      const row = rules.nth(at)
      await row.hover({ timeout: 8000 })
      await row.getByRole('button', { name, exact: true }).click({ timeout: 8000 })
    }
    await choose(1, 'More important')
    await until(status, ['#119944', 2], 10)
    const save = panel.getByRole('button', { name: 'Save', exact: true })
    await choose(0)
    await panel.getByRole('checkbox', { name: /^Stop here/ }).press('Space')
    await save.press('Enter')
    await until(status, ['#119944', 1], 10)
    await choose(0)
    await panel.getByRole('textbox', { name: 'Formula', exact: true }).fill('=B1<$A1')
    await save.press('Enter')
    await until(status, ['#771122', 1], 10)
    await choose(2)
    await panel.getByRole('checkbox', { name: 'Show the number too' }).press('Space')
    await save.press('Enter')
    await until(hidden, [false, 0.25], 10)
    await page.getByRole('button', { name: /^Undo \(/ }).click()
    await until(hidden, [true, 0.25], 10)
    await page.getByRole('button', { name: /^Redo \(/ }).click()
    await until(hidden, [false, 0.25], 10)
    await page.reload()
    await open()
    await choose(2)
    expect(await panel.getByRole('checkbox', { name: 'Show the number too' }).isChecked()).toBe(true)
    expect(await status()).toEqual(['#771122', 1])
  } finally {
    await site.close()
  }
}, 120000)
