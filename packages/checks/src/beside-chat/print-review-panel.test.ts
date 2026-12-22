import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { pagesIn } from '../engines/read-pages.ts'
import { given, inOffice, sent, sheetWith } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn } from '../server/test-office.ts'
import { WorkingAgent } from '../server/working-agent.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

it('S16 F11 T14 scopes worksheet PDF review to printed results across the editor, HTTP and MCP [cap:SH-80]', async () => {
  const site = await Site.open()
  try {
    const acme = await site.found(),
      { boss, shared } = acme
    const seed = await sheetWith(
      boss,
      'Prices',
      [
        [10, '=A1*2'],
        [14, 28],
      ],
      shared,
    )
    const bytes = inOffice(await given(boss, seed), (xml) => xml.replace('<f>A1*2</f>', '<f>FDS("price",A1)</f>'))
    const id = idIn(
      await boss.do('create', {
        type: 'spreadsheet',
        title: 'Report',
        from: await sent(boss, 'Prices.xlsx', bytes),
        in: shared,
        asNew: true,
      }),
    )
    const auth = await agentOf(boss)
    const http = overHttp(auth, site.address).caller
    const agent = new WorkingAgent(overMcp(auth, site.address))
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reviewer', 'viewer')), site.address)
    const outside = overHttp(await agentOf((await company(site.office, 'outside')).boss), site.address).caller
    const setup = {
      edit: 'setPageSetup',
      sheet: 'Sheet1',
      scale: 75,
      header: 'Reviewed page {page}',
      printArea: 'Sheet1!A1:B2',
    }
    expect(await viewer.tryEdit(id, [setup])).toHaveProperty('refused', 'not_allowed')
    await http.edit(id, [setup, { edit: 'setCells', at: 'Sheet1!A1', values: [[12]] }])
    const revision = numberIn(await boss.read(id))
    const ask = { id, format: 'pdf' }
    expect(await outside.send('download', ask)).toHaveProperty('refused', 'not_found')
    const current = await http.do('download', { ...ask, place: 'Sheet1!A2:B2' })
    expect(current).not.toHaveProperty('notExact')
    const reply = await agent.does('download', ask)
    expect(reply).toHaveProperty('notExact', expect.arrayContaining([expect.stringMatching(/Check results in B1/)]))
    expect(await viewer.do('download', ask)).toHaveProperty('notExact', reply['notExact'])
    const first = pagesIn(await agent.bytesOf(reply))[0]
    expect(first?.words.map((w) => w.text).join(' ')).toContain('Check results in B1')
    expect(numberIn(await boss.read(id))).toBe(revision)
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1360, height: 880 })
    await page.getByRole('grid').waitFor()
    await saved(page)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('View').click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Page setup/ }).click({ timeout: 8000 })
    const size = page.getByLabel('Size, in percent', { exact: true })
    expect(await size.inputValue({ timeout: 8000 })).toBe('75')
    await size.fill('100')
    await size.press('Enter')
    await until(async () => numberIn(await boss.read(id)), revision + 1)
    await saved(page)
    await button('Download').click()
    await page.getByRole('menuitem', { name: 'PDF', exact: true }).click()
    await page
      .getByRole('dialog')
      .getByText(/Check results in B1/)
      .waitFor({ timeout: 8000 })
    const [download] = await Promise.all([page.waitForEvent('download'), button('Download it anyway').click()])
    const final = pagesIn(await readFile(await download.path()))[0]
    expect(final?.words.map((w) => w.text).join(' ')).toContain('Reviewed page 1')
    expect(final?.words.map((w) => w.text).join(' ')).toContain('Check results in B1')
    const width = (words: typeof first) => {
      const item = words?.words.find((w) => w.text === '12')
      if (item === undefined) throw Error('Missing printed quantity')
      return item.right - item.x
    }
    expect(width(final) / width(first)).toBeCloseTo(100 / 75, 1)
    expect(numberIn(await boss.read(id))).toBe(revision + 1)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
