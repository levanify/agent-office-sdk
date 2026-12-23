import { readDeck, valueAt, shapesOn } from '@office/deck'
import { expect, it } from 'vitest'
import { given, sheetWith } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D12 L01 links the whole selected slide table from the spreadsheet dialog without adding a chart [cap:SL-33]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'addTable', 'setTableCells', 'linkTo', 'updateLinks'].map((name) => [
      'edit deck ' + name,
      '2026-12-20',
    ]),
  )
  const site = await Site.open({
    announced: { announced: { ...announced, 'edit spreadsheet setCells': '2026-12-20' }, able: {} },
  })
  try {
    const { boss, shared } = await site.found()
    const model = await sheetWith(
      boss,
      'Sales model',
      [
        ['Region', 'Sales'],
        ['East', 23],
        ['West', 48],
      ],
      shared,
    )
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Sales', in: shared }))
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await boss.edit(id, [
      {
        edit: 'addTable',
        name: 'Figures',
        slide: 'Slide 1',
        rows: 3,
        columns: 2,
        position: { x: 100, y: 50, width: 680, height: 410 },
      },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await page.locator('.ao-slide-scroll').click({ timeout: 10000 })
    await page.getByRole('button', { name: 'Links, sources and checks' }).click({ timeout: 6000 })
    await page.getByRole('menuitem', { name: /Link to a spreadsheet/ }).click({ timeout: 6000 })
    const dialog = page.getByRole('dialog', { name: 'Link to a spreadsheet' })
    const mode = dialog.getByRole('combobox', { name: 'Link as', exact: true })
    await mode.waitFor({ timeout: 6000 })
    expect(await mode.locator('option').allTextContents()).toContain('Number or column chart')
    expect(await mode.locator('option').allTextContents()).toContain('Whole table')
    await mode.selectOption({ label: 'Whole table' })
    await dialog.getByLabel('Find a spreadsheet').fill('Sales model')
    await dialog.getByRole('button', { name: 'Find', exact: true }).click()
    await dialog.getByRole('combobox', { name: 'Spreadsheet', exact: true }).selectOption({ label: 'Sales model' })
    await dialog.getByLabel('Cells for the whole table').fill('Sheet1!A1:B3')
    await dialog.getByRole('button', { name: 'Link', exact: true }).click()
    const table = 'Slide 1/Figures'
    const read = async () => {
      const { deck } = readDeck(await given(boss, id))
      return [shapesOn(deck.tree(deck.slides[0]?.path ?? '')).map((s) => s.name), valueAt(deck, table)?.shown]
    }
    const expected = (amount: string) => [
      ['Figures'],
      [
        ['Region', 'Sales'],
        ['East', amount],
        ['West', '48'],
      ],
    ]
    await until(read, expected('23'), 12)
    await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[93]] }])
    await boss.edit(id, [{ edit: 'updateLinks', links: [table] }])
    expect(await read()).toEqual(expected('93'))
  } finally {
    await site.close()
  }
}, 90000)
