import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest'
import type { Page } from 'playwright-core'
import { given, inOffice, merges, sheetWith } from '../server/changed-in-office.ts'
import { idIn, type Caller, type Company } from '../server/test-office.ts'
import { cellsOf, until } from './hands.ts'
import { Site } from './site.ts'

const xlsx = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  rows = 300,
  alone = 20
const pageOf = (n: number): string => `${n + 3} 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 300 400] >> endobj\n`
const filing = (pages: number): Uint8Array =>
  new TextEncoder().encode(
    `%PDF-1.4\n1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n2 0 obj << /Type /Pages /Kids [${Array.from({ length: pages }, (_, n) => `${n + 3} 0 R`).join(' ')}] /Count ${pages} >> endobj\n${Array.from({ length: pages }, (_, n) => pageOf(n)).join('')}trailer << /Root 1 0 R >>\n%%EOF`,
  )
describe('what comes back to the workspace, and what it stands on', () => {
  let site: Site, acme: Company, boss: Caller
  const plan = (title: string, first: number): Promise<string> =>
    sheetWith(
      boss,
      title,
      [
        ['Revenue', first],
        ['Costs', 20],
        ['Left', '=B1-B2'],
      ],
      acme.shared,
    )
  const changed = async (id: string, name: string, from: number, to: number) => ({
    name,
    mimeType: xlsx,
    buffer: Buffer.from(
      inOffice(await vi.waitFor(() => given(boss, id), { timeout: 90_000, interval: 2_000 }), (text, path) =>
        path.includes('worksheets/') ? text.replace(`<v>${from}</v>`, `<v>${to}</v>`) : text,
      ),
    ),
  })
  const uploads = async (
    page: Page,
    files: readonly { readonly name: string; readonly mimeType: string; readonly buffer: Buffer }[],
  ): Promise<void> => {
    await page.getByRole('button', { name: 'New', exact: true }).first().click()
    const [chooser] = await Promise.all([
      page.waitForEvent('filechooser'),
      page.getByRole('menuitem', { name: 'Upload files' }).click(),
    ])
    await chooser.setFiles([...files])
  }
  beforeAll(async () => {
    site = await Site.open()
    acme = await site.found()
    boss = acme.boss
  }, 240_000)
  afterAll(async () => {
    await site.close()
  })

  it('F11 opens the review of a file that was changed in Excel, shows what it changes, and puts it in', async () => {
    const id = await plan('Budget', 60),
      { page, context, problems } = await site.as(boss, `/files/${acme.shared}`)
    await uploads(page, [await changed(id, 'Budget (2).xlsx', 60, 75)])
    const inDraft = page.getByRole('region', { name: 'What this draft changes' })
    await page.getByRole('heading', { name: 'Draft for Budget', exact: true }).waitFor({ timeout: 60_000 })
    const row = inDraft
      .getByRole('listitem')
      .filter({ has: page.getByRole('button', { name: 'Sheet1!B1', exact: true }) })
    expect((await row.innerText()).split('\n').filter((line) => line.trim() !== '')).toEqual(['Sheet1!B1', '60', '75'])
    expect(await cellsOf(boss, id, 'Sheet1!B1:B3')).toEqual([[60], [20], [40]])
    await page.getByRole('button', { name: 'Put the draft in' }).click()
    await page.getByRole('grid').waitFor()
    await until(() => cellsOf(boss, id, 'Sheet1!B1:B3'), [[75], [20], [55]])
    expect(problems).toEqual([])
    await context.close()
  })
  it('F11 gives every file that came back its own way to its review, and keeps the titles of the files', async () => {
    const north = await plan('North', 61),
      south = await plan('South', 62),
      { page, context } = await site.as(boss, `/files/${acme.shared}`),
      back = page.getByRole('list', { name: 'Files being sent' })
    await uploads(page, [
      await changed(north, 'north from Ann.xlsx', 61, 71),
      await changed(south, 'south from Ann.xlsx', 62, 72),
      { name: 'Notes.csv', mimeType: 'text/csv', buffer: Buffer.from('a,b\n1,2\n') },
    ])
    const its = (name: string) => back.getByRole('listitem').filter({ hasText: name })
    await its('south from Ann.xlsx').getByRole('button', { name: 'Look at the changes' }).waitFor({ timeout: 60_000 })
    expect(await back.getByRole('button', { name: 'Look at the changes' }).count()).toBe(2)
    await page.getByRole('button', { name: 'Notes', exact: true }).first().waitFor()
    for (const title of ['North', 'South'])
      expect(await page.locator('.ao-files').getByRole('button', { name: title, exact: true }).count()).toBe(1)
    expect(
      await page
        .locator('.ao-files')
        .getByRole('button', { name: /from Ann/ })
        .count(),
    ).toBe(0)
    await its('south from Ann.xlsx').getByRole('button', { name: 'Look at the changes' }).click()
    await page.getByRole('heading', { name: 'Draft for South', exact: true }).waitFor()
    await page.getByRole('region', { name: 'What this draft changes' }).getByText('72', { exact: true }).waitFor()
    await context.close()
  })
  it('F01 offers the file as it was uploaded only for a file that somebody uploaded', async () => {
    const made = await plan('Made here', 60),
      { page, context } = await site.as(boss, `/files/${made}`),
      offered = async (): Promise<readonly string[]> => {
        await page.getByRole('grid').waitFor()
        await page.getByRole('button', { name: 'Download', exact: true }).click()
        const all = await page.getByRole('menuitem').allInnerTexts()
        await page.keyboard.press('Escape')
        return all
      }
    expect(await offered()).toEqual([
      'Excel file',
      'Excel file with a password',
      'Excel file with numbers instead of formulas',
      'PDF',
      'This sheet as CSV',
      'This sheet as TSV',
      'Text file settings',
      'OpenDocument spreadsheet (ODS)',
      'Excel 97–2003 workbook (XLS)',
      'This sheet as XLS',
      'Excel binary workbook (XLSB)',
      'This sheet as XLSB',
    ])
    await page.goto(`${new URL(page.url()).origin}/files/${acme.shared}`)
    await uploads(page, [{ name: 'Brought.csv', mimeType: 'text/csv', buffer: Buffer.from('a,b\n1,2\n') }])
    await page.getByRole('button', { name: 'Brought', description: 'Rename', exact: true }).waitFor()
    expect(await offered()).toEqual([
      'Excel file',
      'Excel file with a password',
      'Excel file with numbers instead of formulas',
      'PDF',
      'This sheet as CSV',
      'This sheet as TSV',
      'Text file settings',
      'OpenDocument spreadsheet (ODS)',
      'Excel 97–2003 workbook (XLS)',
      'This sheet as XLS',
      'Excel binary workbook (XLSB)',
      'This sheet as XLSB',
      'The file as it was uploaded',
    ])
    await context.close()
  })
  it('L09 opens the page of the citation that was clicked, when two cite different pages of one filing', async () => {
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Cited deck', in: acme.shared })),
      bytes = filing(12)
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'Sales', texts: ['North leads'] },
    ])
    const sent = await boss.do('upload', { name: 'Annual report.pdf', size: bytes.length }),
      upload = idIn(sent, 'uploadId')
    await fetch(idIn(sent, 'url'), {
      method: 'PUT',
      body: Buffer.from(bytes),
      headers: { 'content-type': 'application/octet-stream' },
    })
    const [title = '', body = ''] = [...JSON.stringify(await boss.read(id)).matchAll(/"place":"(Slide \d+\/[^"]+)"/g)]
      .flatMap(([, place]) => place ?? [])
      .slice(-2)
    await boss.edit(id, [
      { edit: 'citeSource', at: title, upload, page: 3, quote: 'three' },
      { edit: 'citeSource', at: body, upload, page: 9, quote: 'nine' },
    ])
    const { page, context } = await site.as(boss, `/files/${id}`),
      source = page.getByRole('complementary', { name: 'Source', exact: true })
    await page.getByRole('button', { name: 'Links, sources and checks' }).click()
    await page.getByRole('menuitem', { name: 'Sources', exact: true }).click()
    for (const [quote, at] of [
      ['nine', 9],
      ['three', 3],
    ] as const) {
      await page
        .locator('.ao-thread')
        .filter({ hasText: quote })
        .getByRole('button', { name: 'An uploaded file' })
        .click()
      await source.getByText(`Page ${at} of 12`).waitFor()
      expect(await source.locator('iframe').getAttribute('src')).toMatch(new RegExp(`#page=${at}$`))
      await source.getByRole('button', { name: 'Close' }).click()
    }
    await context.close()
  })
  it('E09 lists every place that one question stands for, before the person says yes to all of them', async () => {
    const id = await sheetWith(boss, 'Many results', [[1, 2]], acme.shared),
      more = rows - alone
    await boss.edit(id, [
      { edit: 'setCells', at: 'Sheet1!C1', values: Array.from({ length: rows }, () => ['=$A$1*$B$1']) },
    ])
    const draft = idIn(
      await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[5]] }], { draft: 'new' }),
      'draft',
    )
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[3]] }])
    expect(await merges(boss, id, draft)).toMatchObject({ status: 'needs_review' })
    const { page, context, problems } = await site.as(boss, `/review/${id}?draft=${draft}`),
      whole = page.locator('.ao-clashes > li').filter({ hasText: `${more} more places` }),
      list = page.getByRole('region', { name: 'All places of this question' })
    await whole.getByRole('button', { name: `Show all ${more}` }).click()
    await list.getByRole('listitem').first().waitFor()
    expect(
      (await list.getByRole('listitem').first().innerText())
        .split('\n')
        .flatMap((line) => (/^\d+$/.test(line.trim()) ? [line.trim()] : [])),
    ).toEqual(['2', '6', '5', '15'])
    await list.getByRole('button', { name: 'Show more' }).click()
    await until(() => list.getByRole('listitem').count(), more)
    for (const one of await page.locator('.ao-clashes').getByRole('checkbox').all()) await one.check()
    await page.getByRole('button', { name: 'Take the draft' }).click()
    await page.getByRole('button', { name: 'Put the draft in' }).click()
    await page.getByRole('grid').waitFor()
    await until(() => cellsOf(boss, id, 'Sheet1!C300'), [[15]])
    expect(problems).toEqual([])
    await context.close()
  })
})
