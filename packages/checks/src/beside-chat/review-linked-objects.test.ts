import { isRefusal } from '@office/core'
import { readDeck, valueAt } from '@office/deck'
import { chartSays, openChart } from '@office/draw'
import { expect, it } from 'vitest'
import { given, sheetWith } from '../server/changed-in-office.ts'
import { idIn, joins, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const open = () =>
  Site.open({
    announced: {
      announced: {
        'edit spreadsheet setCells': '2026-12-20',
        'edit deck addSlide': '2026-12-20',
        'edit deck addTable': '2026-12-20',
        'edit deck addChart': '2026-12-20',
        'edit deck updateLinks': '2026-12-20',
      },
      able: {},
    },
  })
const figures = (value: number) => [
  ['Quarter', 'Actual'],
  ['Q1', value],
]
const range = 'Sheet1!A1:B2'
async function prepare(site: Site, access: 'owner' | 'editor' | 'viewer') {
  const org = await site.found(),
    { boss, shared } = org
  const author = access === 'owner' ? boss : await joins(site.office, org, 'mia', access)
  const ledger = await sheetWith(boss, 'Ledger', figures(17), shared)
  const model = await sheetWith(boss, 'Scenario forecasts', figures(22), shared)
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Quarterly results', in: shared }))
  await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
  for (const [name, y] of [
    ['Results', 20],
    ['Archive', 250],
  ]) {
    await boss.edit(id, [
      {
        edit: 'addTable',
        name,
        slide: 'Slide 1',
        position: { x: 20, y, width: 220, height: 130 },
        source: { artifact: ledger, range },
      },
    ])
  }
  const base = numberIn(
    await boss.edit(id, [
      {
        edit: 'addChart',
        name: 'Trend',
        on: 'Slide 1',
        kind: 'column',
        data: { artifact: model, range, seriesIn: 'columns' },
      },
    ]),
  )
  const saved = async () => {
    const { deck } = readDeck(await given(boss, id))
    const key = deck.charts.find('Slide 1/Trend')
    if (isRefusal(key)) throw new Error(key.message)
    const file = deck.charts.files(key)
    if (file === undefined) throw new Error('Chart missing from the opened deck')
    const result = openChart(file)
    if (result.kind === 'kept') throw new Error(result.why)
    const table = (name: string) => {
      const anchor = deck.anchorFor('Slide 1/' + name)
      return {
        value: valueAt(deck, 'Slide 1/' + name + '/B2')?.shown[0]?.[0],
        revisions: deck.margin.links.filter((l) => l.at.startsWith(anchor + '/')).map((l) => l.revision),
      }
    }
    return {
      results: table('Results'),
      archive: table('Archive'),
      trend: chartSays(result.chart).rows[0]?.[1],
      chart: deck.margin.links.filter((l) => l.artifact === model).map((l) => l.revision),
    }
  }
  const change = async (artifact: string, n: number) =>
    numberIn(await boss.edit(artifact, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[n]] }]))
  if (access === 'editor') {
    await boss.approve(await boss.do('share', { id: model, change: { kind: 'restrict', on: true } }))
    expect(await author.send('fetch', { id: model, what: 'outline' })).toMatchObject({ refused: 'not_found' })
  }
  const first = await change(ledger, 41)
  await change(model, 573)
  const { page } = await site.as(author, '/files/' + id)
  await page.getByRole('button', { name: 'Links, sources and checks' }).click({ timeout: 12000 })
  await page.getByRole('menuitem', { name: 'Links', exact: true }).click({ timeout: 6000 })
  await page.getByRole('region', { name: 'Links to spreadsheets' }).waitFor({ timeout: 7500 })
  const group = page.getByRole('region', { name: 'Review linked objects' })
  const pick = (name: string) => group.getByRole('checkbox', { name: 'Slide 1/' + name, exact: true })
  const apply = group.getByRole('button', { name: 'Update selection', exact: true })
  const review = group.getByRole('button', { name: 'Review selection', exact: true })
  const proposal = group.getByRole('region', { name: 'Proposed changes' })
  return {
    page,
    group,
    pick,
    review,
    apply,
    proposal,
    base,
    first,
    saved,
    advance: () => change(model, 632),
    revision: async () => numberIn(await boss.read(id)),
  }
}
it('L04 L07 reviews just a table and chart, refuses stale previews and updates both in one deck change [cap:SL-33]', async () => {
  const site = await open()
  try {
    const { page, group, pick, review, apply, proposal, base, first, saved, advance, revision } = await prepare(
      site,
      'owner',
    )
    expect(await group.count()).toBe(1)
    expect(await group.getByRole('checkbox').count()).toBe(3)
    expect(await review.isDisabled()).toBe(true)
    const before = await saved()
    expect(before).toMatchObject({ results: { value: '17' }, archive: { value: '17' }, trend: '22' })
    await pick('Results').check()
    await pick('Trend').check()
    const preview = async (n: number) => {
      await review.click()
      await proposal.waitFor({ timeout: 12000 })
      const words = await proposal.innerText()
      expect(words).toContain('Ledger')
      expect(words).toContain('Scenario forecasts')
      expect(words).toContain('Sheet1!B2')
      expect(words).toContain('17')
      expect(words).toContain('41')
      expect(words).toContain(String(n))
      expect(words).not.toContain('Archive')
      expect(await apply.isEnabled()).toBe(true)
    }
    await preview(573)
    await pick('Trend').uncheck()
    expect(await proposal.count()).toBe(0)
    expect(await apply.isDisabled()).toBe(true)
    await pick('Trend').check()
    await preview(573)
    const second = await advance()
    await apply.click()
    await page
      .getByText(/spreadsheet revision changed/i)
      .first()
      .waitFor({ timeout: 10000 })
    expect(await revision()).toBe(base)
    expect(await saved()).toEqual(before)
    await pick('Results').check()
    await pick('Trend').check()
    await preview(632)
    await apply.click()
    await until(
      saved,
      {
        results: { value: '41', revisions: Array.from({ length: 4 }, () => first) },
        archive: before.archive,
        trend: '632',
        chart: [second],
      },
      12,
    )
    expect(await revision()).toBe(base + 1)
    await page
      .locator('.ao-deck-bar')
      .getByRole('button', { name: /^Undo \(/ })
      .click({ timeout: 8000 })
    await until(saved, before, 12)
    expect(await revision()).toBe(base + 2)
  } finally {
    await site.close()
  }
}, 120000)
it('L04 refuses the entire review after losing access to a previously shared chart source [cap:SL-33]', async () => {
  const site = await open()
  try {
    const { group, pick, review, apply, proposal, base, revision } = await prepare(site, 'editor')
    expect(await group.count()).toBe(1)
    await pick('Results').check()
    await pick('Trend').check()
    await review.click()
    await group.getByText('Check access and linked ranges before trying again.').waitFor({ timeout: 12000 })
    expect(await group.innerText()).not.toMatch(/Scenario forecasts|573/)
    expect(await proposal.count()).toBe(0)
    expect(await apply.isDisabled()).toBe(true)
    expect(await revision()).toBe(base)
  } finally {
    await site.close()
  }
}, 120000)
it('L04 keeps selection updates out of reach for a slide viewer [cap:SL-33]', async () => {
  const site = await open()
  try {
    const { apply, review, base, revision } = await prepare(site, 'viewer')
    expect(await apply.count()).toBe(0)
    expect(await review.count()).toBe(0)
    expect(await revision()).toBe(base)
  } finally {
    await site.close()
  }
}, 120000)
