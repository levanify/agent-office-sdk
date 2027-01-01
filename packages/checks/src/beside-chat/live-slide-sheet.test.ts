import { readDeck, valueAt } from '@office/deck'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { given } from '../server/changed-in-office.ts'
import { idIn, joins, listIn, numberIn } from '../server/test-office.ts'
import { cellsOf, isShown, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const table = 'Slide 1/Review'
const open = () =>
  Site.open({
    announced: {
      announced: {
        'edit spreadsheet setCells': '2026-12-20',
        'edit deck addSlide': '2026-12-20',
        'edit deck addTable': '2026-12-20',
        'edit deck setTableCells': '2026-12-20',
        'edit deck updateLinks': '2026-12-20',
      },
      able: {},
    },
  })
async function mounted(site: Site, shared: boolean) {
  const org = await site.found(),
    { boss } = org
  const model = idIn(
    await boss.do('create', { type: 'spreadsheet', title: 'Operating model', ...(shared ? { in: org.shared } : {}) }),
  )
  const input = await boss.edit(model, [
    {
      edit: 'setCells',
      at: 'Sheet1!D4',
      values: [
        ['Input', 17],
        ['Twice', '=E4*2'],
      ],
    },
  ])
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Quarterly review', in: org.shared }))
  await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
  await boss.edit(id, [
    {
      edit: 'addTable',
      name: 'Review',
      slide: 'Slide 1',
      rows: 2,
      columns: 2,
      position: { x: 100, y: 50, width: 680, height: 410 },
    },
  ])
  const linked = await boss.edit(id, [
    { edit: 'setTableCells', table, cells: 'all', source: { artifact: model, range: 'Sheet1!D4:E5' } },
  ])
  const history = async (file: string) =>
    listIn(await boss.do('fetch', { id: file, what: 'history' }), 'changes', giving({ revision: Schema.Finite })).map(
      (c) => c.revision,
    )
  const shown = async () => valueAt(readDeck(await given(boss, id)).deck, table)?.shown
  expect(await shown()).toEqual([
    ['Input', '17'],
    ['Twice', '34'],
  ])
  const reader = shared ? boss : await joins(site.office, org, 'mia', 'editor')
  const { page } = await site.as(reader, '/files/' + id)
  await page.locator('.ao-slide-scroll').click({ timeout: 10000 })
  const enter = page.getByRole('button', { name: 'Edit live sheet', exact: true })
  await until(() => enter.count(), 1, 5)
  await enter.click()
  const frame = page.getByRole('region', { name: 'Live spreadsheet' })
  return {
    page,
    frame,
    id,
    model,
    history,
    shown,
    boss,
    deckRevision: numberIn(linked),
    modelRevision: numberIn(input),
  }
}
it('D12 L04 edits a live spreadsheet in a slide and keeps recalculation and both undo histories independent [cap:SL-34]', async () => {
  const site = await open()
  try {
    const { page, frame, id, model, history, shown, boss, deckRevision, modelRevision } = await mounted(site, true)
    await frame.getByRole('grid').waitFor({ timeout: 12000 })
    expect(await isShown(page)).toContain('Quarterly review')
    expect(await frame.innerText()).toContain('Sheet1!D4:E5')
    expect(await frame.getByLabel('Go to a cell or a name').inputValue()).toMatch(/^D4/)
    await toCell(page, 'E4')
    await page.keyboard.type('26')
    await page.keyboard.press('Enter')
    const latest = () => cellsOf(boss, model, 'Sheet1!E4:E5')
    await until(latest, [[26], [52]], 10)
    expect((await history(id))[0]).toBe(deckRevision)
    expect((await history(model))[0]).toBe(modelRevision + 1)
    await frame.getByRole('button', { name: 'Update slide table', exact: true }).click({ timeout: 6000 })
    const after = [
      ['Input', '26'],
      ['Twice', '52'],
    ]
    await until(shown, after, 12)
    expect((await history(id))[0]).toBe(deckRevision + 1)
    await frame.getByRole('button', { name: /^Undo \(/ }).click({ timeout: 6000 })
    await until(latest, [[17], [34]], 10)
    expect((await history(model))[0]).toBe(modelRevision + 2)
    expect(await shown()).toEqual(after)
    await frame.getByRole('button', { name: 'Return to slide', exact: true }).click({ timeout: 6000 })
    await page.getByRole('button', { name: /^Undo \(/ }).click({ timeout: 6000 })
    await until(
      shown,
      [
        ['Input', '17'],
        ['Twice', '34'],
      ],
      10,
    )
    expect((await history(id))[0]).toBe(deckRevision + 2)
    expect((await history(model))[0]).toBe(modelRevision + 2)
    expect(await latest()).toEqual([[17], [34]])
  } finally {
    await site.close()
  }
}, 120000)
it('L04 refuses a private live spreadsheet to a slide editor without leaking the workbook title [cap:SL-34]', async () => {
  const site = await open()
  try {
    const { page, frame, history, id, model, modelRevision, deckRevision } = await mounted(site, false)
    await frame.getByRole('alert').waitFor({ timeout: 10000 })
    expect(await frame.getByRole('alert').innerText()).toContain('access')
    expect(await page.locator('body').innerText()).not.toContain('Operating model')
    expect(await frame.getByRole('grid').count()).toBe(0)
    expect((await history(id))[0]).toBe(deckRevision)
    expect((await history(model))[0]).toBe(modelRevision)
  } finally {
    await site.close()
  }
}, 120000)
