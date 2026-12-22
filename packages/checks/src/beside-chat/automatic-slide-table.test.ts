import { readDeck, valueAt } from '@office/deck'
import { expect, it } from 'vitest'
import { given, sheetWith } from '../server/changed-in-office.ts'
import { idIn, joins, numberIn } from '../server/test-office.ts'
import { cellsOf, until } from './hands.ts'
import { Site } from './site.ts'

const open = () =>
  Site.open({
    announced: {
      announced: {
        'edit spreadsheet setCells': '2026-12-20',
        'edit deck addSlide': '2026-12-20',
        'edit deck addTable': '2026-12-20',
        'edit deck updateLinks': '2026-12-20',
      },
      able: {},
    },
  })
async function linked(site: Site) {
  const org = await site.found(),
    { boss, shared } = org
  const mia = await joins(site.office, org, 'mia', 'editor')
  const model = await sheetWith(
    boss,
    'Model',
    [
      ['Units', 12],
      ['Double', '=B1*2'],
    ],
    shared,
  )
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Quarterly review', in: shared }))
  await boss.edit(id, [{ edit: 'addSlide', where: 'end', layout: 'Blank' }])
  const base = numberIn(
    await boss.edit(id, [
      {
        edit: 'addTable',
        name: 'Report',
        slide: 'Slide 1',
        position: { x: 100, y: 40, width: 680, height: 410 },
        source: { artifact: model, range: 'Sheet1!A1:B2' },
      },
    ]),
  )
  const { page } = await site.as(mia, '/files/' + id)
  await page.locator('.ao-slide-scroll').click({ timeout: 10000 })
  await page.getByRole('button', { name: 'Edit live sheet', exact: true }).click({ timeout: 8000 })
  const frame = page.getByRole('region', { name: 'Live spreadsheet' })
  await frame.getByRole('grid').waitFor({ timeout: 12000 })
  const enable = frame.getByRole('button', { name: 'Auto-update while open', exact: true })
  const pause = frame.getByRole('button', { name: 'Pause automatic updates', exact: true })
  expect(await enable.count()).toBe(1)
  expect(await pause.count()).toBe(0)
  const deckRevision = async () => numberIn(await boss.read(id))
  expect(await deckRevision()).toBe(base)
  await enable.click({ timeout: 8000 })
  await pause.waitFor({ timeout: 5000 })
  const change = async (n: number, cell = 'B1') =>
    numberIn(await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!' + cell, values: [[n]] }]))
  const saved = async () => valueAt(readDeck(await given(boss, id)).deck, 'Slide 1/Report')?.shown
  return { model, boss, base, frame, page, change, saved, deckRevision, pause, enable }
}
it('L04 follows committed spreadsheet changes while open and pauses when a person undoes the refresh [cap:SL-33]', async () => {
  const site = await open()
  try {
    const { model, boss, base, frame, page, change, saved, deckRevision, pause, enable } = await linked(site)
    const unrelated = await change(98, 'F9')
    await frame.getByText('Checked spreadsheet revision ' + unrelated, { exact: true }).waitFor({ timeout: 12000 })
    expect(await deckRevision()).toBe(base)
    const revision = await change(31)
    await until(
      saved,
      [
        ['Units', '31'],
        ['Double', '62'],
      ],
      15,
    )
    expect(await deckRevision()).toBe(base + 1)
    expect(numberIn(await boss.read(model))).toBe(revision)
    await page
      .locator('.ao-deck-bar')
      .getByRole('button', { name: /^Undo \(/ })
      .click({ timeout: 6000 })
    await until(
      saved,
      [
        ['Units', '12'],
        ['Double', '24'],
      ],
      12,
    )
    await frame.getByText(/Automatic updates paused/).waitFor({ timeout: 10000 })
    expect(await pause.count()).toBe(0)
    expect(await enable.count()).toBe(1)
    expect(await cellsOf(boss, model, 'Sheet1!B1:B2')).toEqual([[31], [62]])
    const latest = await change(44)
    await frame.getByText('Revision ' + latest, { exact: true }).waitFor({ timeout: 12000 })
    expect(await deckRevision()).toBe(base + 2)
    expect(await saved()).toEqual([
      ['Units', '12'],
      ['Double', '24'],
    ])
  } finally {
    await site.close()
  }
}, 120000)
it('L04 closes the live grid and stops automatic updates when spreadsheet access is revoked [cap:SL-33] [cap:SL-34]', async () => {
  const site = await open()
  try {
    const { model, boss, base, frame, change, saved, deckRevision, pause } = await linked(site)
    await boss.approve(await boss.do('share', { id: model, change: { kind: 'restrict', on: true } }))
    await frame.getByText(/Check your access/).waitFor({ timeout: 14000 })
    await change(9928)
    expect(await frame.getByRole('grid').count()).toBe(0)
    expect(await pause.count()).toBe(0)
    expect(await frame.innerText()).not.toMatch(/9928|19856/)
    expect(await deckRevision()).toBe(base)
    expect(await saved()).toEqual([
      ['Units', '12'],
      ['Double', '24'],
    ])
  } finally {
    await site.close()
  }
}, 120000)
