import { OfficePackage } from '@office/ooxml'
import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sheetWith } from '../server/changed-in-office.ts'
import { agentOf, type Caller } from '../server/test-office.ts'
import { WorkingAgent } from '../server/working-agent.ts'
import { saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const Found = Schema.Struct({ objects: Schema.Array(Schema.Struct({ text: Schema.String })) }),
  Look = Schema.Struct({ bold: Schema.Boolean, italic: Schema.Boolean })
const opened = async (page: Page) => {
  await page.getByRole('grid').waitFor()
  await saved(page)
}
const press = async (page: Page, name: string) => {
  await page.getByRole('button', { name, exact: true }).click()
}
const undo = async (page: Page) => {
  await page.getByRole('button', { name: /^Undo \(/ }).click()
  await saved(page)
}
const redo = async (page: Page) => {
  await page.getByRole('button', { name: /^Redo \(/ }).click()
  await saved(page)
}
const tabsOf = async (page: Page) =>
  await page.getByRole('tablist', { name: 'Sheets' }).getByRole('tab').allInnerTexts()
const downloaded = async (who: Caller, id: string) => {
  const agent = new WorkingAgent(await agentOf(who))
  return OfficePackage.open(await agent.bytesOf(await agent.does('download', { id, format: 'office' })))
}
const announcing = (...names: readonly string[]) => ({
  announced: {
    announced: Object.fromEntries(names.map((name) => ['edit spreadsheet ' + name, '2026-12-20'])),
    able: {},
  },
})

it('H14 S09 moves a chart from the grid to its own tab, takes it back and exports it as a chart sheet [cap:SH-57]', async () => {
  const site = await Site.open(announcing('moveChartToSheet', 'addChart', 'setCells'))
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(
      boss,
      'Trend',
      [
        ['Month', 'Sales'],
        ['May', 12],
        ['June', 18],
      ],
      shared,
    )
    await boss.edit(id, [
      { edit: 'addChart', on: 'Sheet1!E2', kind: 'line', title: 'Sales', data: { range: 'Sheet1!A1:B3' } },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await opened(page)
    const grid = await page.getByRole('grid').boundingBox()
    if (grid === null) throw new Error('No grid')
    await page.mouse.dblclick(grid.x + 34 + 4 * 64 + 40, grid.y + 120)
    await press(page, 'Move to chart tab')
    await saved(page)
    const chartSheets = async () =>
      (await downloaded(boss, id)).paths.filter((path) => path.startsWith('xl/chartsheets/sheet'))
    expect(await tabsOf(page)).toHaveLength(2)
    expect(await chartSheets()).toHaveLength(1)
    await undo(page)
    expect(await tabsOf(page)).toEqual(['Sheet1'])
    expect(await chartSheets()).toEqual([])
    await redo(page)
    await page.reload()
    await opened(page)
    expect(await tabsOf(page)).toHaveLength(2)
  } finally {
    await site.close()
  }
}, 90_000)

it('S18 locks the tabs from the Data menu, lets only the ticked action through and unlocks them again [cap:SH-69]', async () => {
  const site = await Site.open(announcing('protectWorkbook', 'renameSheet', 'addSheet', 'setCells'))
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Plan', [['Input', 1]], shared),
      add = (name: string) => boss.tryEdit(id, [{ edit: 'addSheet', name, position: 1 }]),
      locks = async () => (await downloaded(boss, id)).text('xl/workbook.xml')?.includes('lockStructure="1"')
    const { page } = await site.as(boss, '/files/' + id)
    await opened(page)
    const dialog = async () => {
      await press(page, 'Data')
      await page.getByRole('menuitem', { name: 'Workbook structure', exact: true }).click()
      return page.getByRole('dialog', { name: 'Workbook structure' })
    }
    const first = await dialog()
    await first.getByText('Rename sheets', { exact: true }).click()
    await press(page, 'Lock structure')
    await saved(page)
    expect(await add('Blocked')).toMatchObject({ refused: 'not_allowed' })
    await boss.edit(id, [{ edit: 'renameSheet', sheet: 'Sheet1', name: 'Income' }])
    await until(() => tabsOf(page), ['Income'])
    expect(await locks()).toBe(true)
    await dialog()
    await press(page, 'Unlock')
    await saved(page)
    expect(await locks()).toBe(false)
    expect(await add('Allowed')).not.toHaveProperty('refused')
    await until(() => tabsOf(page), ['Allowed', 'Income'])
  } finally {
    await site.close()
  }
}, 90_000)

it('S07 M01 records formatting in the panel and replays it on another cell in one step [cap:SH-82]', async () => {
  const site = await Site.open(announcing('recordOperations', 'setStyle', 'setCells'))
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Looks', [['First', 'Second', 'Third']], shared)
    const { page } = await site.as(boss, '/files/' + id)
    await opened(page)
    await toCell(page, 'A1')
    await page.keyboard.press('ControlOrMeta+1')
    await press(page, 'Record formatting')
    await toCell(page, 'A1')
    await page.keyboard.press('ControlOrMeta+b')
    await page.keyboard.press('ControlOrMeta+i')
    await saved(page)
    await page.getByText('Recording formats · 2 steps').waitFor()
    await press(page, 'Stop recording')
    await toCell(page, 'C1')
    await press(page, 'Replay formatting')
    await saved(page)
    const look = async (cell: string) => {
      const found = Schema.decodeUnknownSync(Found)(
          await boss.do('fetch', { id, what: 'object', place: 'Sheet1!@formats:' + cell }),
        ),
        { bold, italic } = Schema.decodeUnknownSync(Look)(JSON.parse(found.objects[0]?.text ?? ''))
      return [bold, italic]
    }
    const looks = async () => [await look('A1'), await look('B1'), await look('C1')]
    const plain = [false, false],
      both = [true, true]
    await until(looks, [both, plain, both])
    await undo(page)
    await until(looks, [both, plain, plain])
    await redo(page)
    await until(looks, [both, plain, both])
    expect(await page.getByText('Recording formats').count()).toBe(0)
  } finally {
    await site.close()
  }
}, 90_000)
