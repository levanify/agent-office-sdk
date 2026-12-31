import { readFile } from 'node:fs/promises'
import type { Download } from 'playwright-core'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { given, inOffice, sent } from '../server/changed-in-office.ts'
import { idIn, listIn, saying, type Caller, type Company } from '../server/test-office.ts'
import { Site } from './site.ts'

const rows = Array.from({ length: 12 }, (_, i) => i + 1),
  pictures = process.env['PICTURES'],
  Said = giving({ by: Schema.String, says: Schema.String }),
  State = giving({ state: Schema.String, value: Schema.optional(Schema.Unknown) })
describe('what a person is told before a file leaves', () => {
  let site: Site, acme: Company, boss: Caller, prices: string, doubted: string
  beforeAll(async () => {
    site = await Site.open()
    acme = await site.found()
    boss = acme.boss
    const made = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Made', in: acme.shared }))
    await boss.edit(made, [
      { edit: 'setCells', at: 'Sheet1!A1', values: [[10, '=A1*2']] },
      { edit: 'setCells', at: 'Sheet1!C1', values: rows.map((n) => [`=$B$1+${n}`]) },
    ])
    const bytes = inOffice(await given(boss, made), (text) =>
      text.replace('<f>A1*2</f>', '<f>ACMEPRICE("price",A1)</f>'),
    )
    prices = idIn(
      await boss.do('create', {
        type: 'spreadsheet',
        title: 'Prices',
        in: acme.shared,
        from: await sent(boss, 'Prices.xlsx', bytes),
        asNew: true,
      }),
    )
    await boss.edit(prices, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[11]] }])
    const swallows = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Made too', in: acme.shared }))
    await boss.edit(swallows, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[10, '=A1*2', '=IFERROR(B1,0)']] }])
    const price = inOffice(await given(boss, swallows), (text) =>
      text.replace('<f>A1*2</f>', '<f>ACMEPRICE("price",A1)</f>'),
    )
    doubted = idIn(
      await boss.do('create', {
        type: 'spreadsheet',
        title: 'Doubted',
        in: acme.shared,
        from: await sent(boss, 'Doubted.xlsx', price),
        asNew: true,
      }),
    )
    await boss.edit(doubted, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[11]] }])
  }, 240_000)
  afterAll(async () => {
    await site.close()
  })
  const opens = async (id: string, format: string) => {
    const { page, context } = await site.as(boss, `/files/${id}`),
      came: Download[] = []
    page.on('download', (file) => {
      came.push(file)
    })
    await page.getByRole('button', { name: 'Download' }).click()
    await page.getByRole('menuitem', { name: format, exact: true }).click()
    return {
      page,
      context,
      came,
      picture: async (name: string) => {
        if (pictures !== undefined) await page.screenshot({ path: `${pictures}/${name}.png` })
      },
    }
  }

  it('F11 confirms only the 500 inputs on the reviewed page and leaves input 501 and its dependent stale', async () => {
    const made = idIn(await boss.do('create', { type: 'spreadsheet', title: '501 inputs', in: acme.shared }))
    await boss.edit(made, [
      { edit: 'setCells', at: 'Sheet1!A1', values: [[10]] },
      { edit: 'setCells', at: 'Sheet1!B1', values: Array.from({ length: 501 }, () => ['=$A$1*2']) },
      { edit: 'setCells', at: 'Sheet1!B502', values: [['=SUM(B1:B501)']] },
    ])
    const bytes = inOffice(await given(boss, made), (text) =>
      text.replaceAll('<f>$A$1*2</f>', '<f>ACMEPRICE("price",$A$1)</f>'),
    )
    const id = idIn(
      await boss.do('create', {
        type: 'spreadsheet',
        title: 'Review inputs',
        in: acme.shared,
        from: await sent(boss, 'Inputs.xlsx', bytes),
        asNew: true,
      }),
    )
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[11]] }])
    const { page, context, came } = await opens(id, 'Excel file')
    try {
      const dialog = page.getByRole('dialog')
      await dialog.getByText('Sheet1!B500', { exact: true }).waitFor()
      expect(await dialog.getByRole('listitem').count()).toBe(500)
      const changed = page.waitForResponse((r) => r.url().endsWith('/v1/edit'))
      await dialog.getByRole('button', { name: 'They still hold' }).click()
      await changed
      const left = await boss.do('download', { id, format: 'office' })
      expect(listIn(left, 'notCurrent', Schema.Struct({ place: Schema.String })).map((item) => item.place)).toEqual([
        'Sheet1!B501',
        'Sheet1!B502',
      ])
      await dialog.getByText('Sheet1!B501', { exact: true }).waitFor()
      expect(await dialog.getByRole('checkbox').count()).toBe(1)
      expect(came).toHaveLength(0)
    } finally {
      await context.close()
    }
  }, 120_000)
  it('F11 asks before a csv with old numbers leaves, shows every one of them, and gives the list along', async () => {
    const { page, context, came, picture } = await opens(prices, 'This sheet as CSV'),
      asked = page.getByRole('dialog')
    for (const n of rows) await asked.getByText(`Sheet1!C${n}`, { exact: true }).waitFor()
    await picture('csv')
    expect(came).toHaveLength(0)
    await asked.getByRole('button', { name: /^(Yes|Approve|Allow)/ }).click()
    await expect
      .poll(() => came.map((f) => f.suggestedFilename()).toSorted(), { timeout: 30_000 })
      .toEqual(['Prices, numbers that are not current.csv', 'Prices.csv'])
    const list = await readFile(
      (await came.find((f) => f.suggestedFilename().includes('not current'))?.path()) ?? '',
      'utf8',
    )
    for (const n of rows) expect(list).toContain(`"Sheet1!C${n}"`)
    expect(await asked.count()).toBe(0)
    await context.close()
  }, 120_000)
  it('F11 lists all old numbers of a workbook before it leaves, and what a pdf shows only approximately', async () => {
    const book = await opens(prices, 'Excel file')
    await book.page.getByRole('heading', { name: 'Some numbers in it are not current' }).waitFor()
    expect(await book.page.getByRole('dialog').getByRole('listitem').count()).toBe(rows.length + 1)
    await book.picture('workbook')
    await book.context.close()
    const deck = idIn(await boss.do('create', { type: 'deck', title: 'Fonts', in: acme.shared }))
    await boss.edit(deck, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Sales' },
      { edit: 'setTextStyle', at: 'Slide 1/Title 1', style: { font: 'Papyrus' } },
    ])
    const pdf = await opens(deck, 'PDF')
    await pdf.page
      .getByRole('dialog')
      .getByText(/Papyrus/)
      .waitFor()
    await pdf.picture('pdf')
    await pdf.page.getByRole('button', { name: 'Download it anyway' }).click()
    await expect.poll(() => pdf.came.map((f) => f.suggestedFilename()), { timeout: 30_000 }).toEqual(['Fonts.pdf'])
    await pdf.context.close()
  }, 120_000)
  it('F11 lets a person take a copy with all formulas, after the page said what can be wrong in it', async () => {
    const { page, context, came, picture } = await opens(doubted, 'Excel file')
    await page.getByRole('button', { name: 'Copy to refresh in Excel' }).click()
    const asked = page.getByRole('dialog')
    await asked.getByText(/without the add-in/).waitFor()
    await picture('refresh')
    expect(came).toHaveLength(0)
    await asked.getByRole('button', { name: 'I understand. Download it' }).click()
    await expect.poll(() => came.map((f) => f.suggestedFilename()), { timeout: 30_000 }).toContain('Doubted.xlsx')
    const [newest] = listIn(await boss.do('fetch', { id: doubted, what: 'history' }), 'changes', Said)
    expect(newest).toMatchObject({ by: 'boss', says: saying('to refresh in Excel') })
    await context.close()
  }, 120_000)
  it('F11 lets a person say in the list that the old numbers still hold, and then the file leaves without a question', async () => {
    const { page, context, came } = await opens(doubted, 'Excel file')
    await page.getByRole('button', { name: 'They still hold' }).click()
    await expect.poll(() => came.map((f) => f.suggestedFilename()), { timeout: 60_000 }).toEqual(['Doubted.xlsx'])
    expect(await page.getByRole('dialog').count()).toBe(0)
    expect(await boss.do('download', { id: doubted, format: 'csv' })).toMatchObject({ status: 'ready', notCurrent: [] })
    await context.close()
  }, 120_000)
  it('F11 lets a person say it for one number in the list of checks', async () => {
    const { page, context } = await site.as(boss, `/files/${prices}`)
    await page.getByRole('button', { name: 'Formulas', exact: true }).click()
    await page.getByRole('menuitem', { name: /Check/ }).click()
    await page.getByRole('button', { name: /^Check / }).click()
    await page.getByRole('button', { name: 'Still holds' }).click()
    if (pictures !== undefined) await page.screenshot({ path: `${pictures}/checks.png` })
    const now = async (): Promise<readonly unknown[]> =>
      listIn(await boss.read(prices, { place: 'Sheet1!B1' }), 'cells', Schema.Array(State))
        .flat()
        .map((c) => [c.state, c.value])
    await expect.poll(now, { timeout: 30_000 }).toEqual([['saved', 20]])
    expect(await page.getByRole('button', { name: 'Still holds' }).count()).toBe(0)
    await context.close()
  }, 120_000)
})
