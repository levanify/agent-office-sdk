import { readDeck, valueAt, notesOf } from '@office/deck'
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
        'edit deck setNotes': '2026-12-20',
        'edit deck addTable': '2026-12-20',
        'edit deck updateLinks': '2026-12-20',
      },
      able: {},
    },
  })
async function start(site: Site, role: 'editor' | 'viewer') {
  const org = await site.found(),
    { boss, shared } = org
  const person = await joins(site.office, org, 'mia', role)
  const model = await sheetWith(
    boss,
    'Worksheet',
    [
      ['Inputs', 16],
      ['Total', '=B1*3'],
    ],
    shared,
  )
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Figures', in: shared }))
  await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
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
  const change = async (n: number) =>
    numberIn(await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[n]] }]))
  const revision = await change(23)
  const saved = async () => {
    const { deck } = readDeck(await given(boss, id))
    const path = deck.slides[0]?.path ?? ''
    return {
      notes: notesOf(deck, path),
      rows: valueAt(deck, 'Slide 1/Report')?.shown,
      revisions: deck.margin.links.map((l) => l.revision),
    }
  }
  const { page } = await site.as(person, '/files/' + id)
  await page.locator('.ao-slide-scroll').click({ timeout: 12000 })
  const openSheet = page.getByRole('button', { name: 'Edit live sheet', exact: true })
  await openSheet.click({ timeout: 7000 })
  const frame = page.getByRole('region', { name: 'Live spreadsheet' })
  await frame.getByRole('grid').waitFor({ timeout: 14000 })
  const update = frame.getByRole('button', { name: 'Update slide table', exact: true })
  const revert = frame.getByRole('button', { name: 'Revert table update', exact: true })
  expect(await revert.count()).toBe(0)
  return { id, model, boss, base, revision, saved, page, openSheet, frame, update, revert, change }
}
it('L04 reverts the last table update across later speaker notes and retires it on a competing refresh [cap:SL-33]', async () => {
  const site = await open()
  try {
    const { id, model, boss, base, revision, saved, page, openSheet, frame, update, revert, change } = await start(
      site,
      'editor',
    )
    const before = await saved()
    const current = {
      notes: '',
      rows: [
        ['Inputs', '23'],
        ['Total', '69'],
      ],
      revisions: Array.from({ length: 4 }, () => revision),
    }
    await update.click({ timeout: 8000 })
    await until(saved, current, 12)
    await frame.getByRole('button', { name: 'Return to slide' }).click()
    const notes = 'Discuss the timeline after this slide'
    const field = page.getByLabel('Notes for the speaker')
    await field.fill(notes)
    await field.press('Escape')
    await until(saved, { ...current, notes }, 10)
    await openSheet.click({ timeout: 6000 })
    await frame.getByRole('grid').waitFor({ timeout: 10000 })
    expect(await revert.count()).toBe(1)
    await revert.click({ timeout: 8000 })
    await until(saved, { ...before, notes }, 12)
    expect(numberIn(await boss.read(id))).toBe(base + 3)
    expect(numberIn(await boss.read(model))).toBe(revision)
    expect(await cellsOf(boss, model, 'Sheet1!B1:B2')).toEqual([[23], [69]])
    await page
      .locator('.ao-deck-bar')
      .getByRole('button', { name: /^Redo \(/ })
      .click({ timeout: 7000 })
    await until(saved, { ...current, notes }, 10)
    await revert.waitFor({ timeout: 6000 })
    const next = await change(35)
    await boss.edit(id, [
      { edit: 'updateLinks', links: ['Slide 1/Report'], sourceRevisions: [{ artifact: model, revision: next }] },
    ])
    await until(() => revert.count(), 0, 10)
    expect(await saved()).toEqual({
      notes,
      rows: [
        ['Inputs', '35'],
        ['Total', '105'],
      ],
      revisions: Array.from({ length: 4 }, () => next),
    })
  } finally {
    await site.close()
  }
}, 120000)
it('L04 keeps table update and revert unavailable to a slide viewer [cap:SL-33]', async () => {
  const site = await open()
  try {
    const { id, boss, base, frame, update, revert } = await start(site, 'viewer')
    expect(await update.count()).toBe(0)
    expect(await revert.count()).toBe(0)
    expect(await frame.getByRole('button', { name: 'Auto-update while open' }).count()).toBe(0)
    expect(numberIn(await boss.read(id))).toBe(base)
  } finally {
    await site.close()
  }
}, 120000)
