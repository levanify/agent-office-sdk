import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { given } from '../server/changed-in-office.ts'
import { Caller, listIn } from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { Site } from './site.ts'

const chatPage = await builtPage('chat')

it('U01 H14 writes chat charts through an agent request and downloads native Excel and PowerPoint parts', async () => {
  const site = await Site.open()
  try {
    await site.found()
    const table = { type: 'spreadsheet', title: 'Revenue', rows: [['Quarter', 'Sales'], ['Q1', 4], ['Q2', 7]], chart: 'column' }
    const deck = { type: 'deck', title: 'Expenses', slides: [{ title: 'Cases', kind: 'pareto', labels: ['A', 'B', 'C'], series: [{ name: 'Issues', values: [2, 5, 3] }] }, { title: 'Next steps', body: 'Investigate B' }] }
    const text = JSON.stringify({ reply: 'Ready', files: [table, deck] })
    const requests: object[] = []
    const address = await site.chat(chatPage, undefined, (request) => {
      requests.push(request)
      return Promise.resolve(Response.json({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text }] }] }))
    })
    const boss = new Caller(site.office, await (await fetch(`${address}/office-token`, { method: 'POST', headers: { origin: address } })).text())
    const { page } = await site.window()
    await page.goto(address)
    await page.getByLabel('Message').fill('Create a sales workbook with a column chart and a deck with a Pareto chart.')
    await page.getByRole('button', { name: 'Send', exact: true }).click()
    await page.getByText('Ready', { exact: true }).first().waitFor({ timeout: 15000 })
    expect(requests).toMatchObject([{ model: 'gpt-6.2-sol', store: false }])
    const items = listIn(await boss.do('search', {}), 'results', z.object({ id: z.string(), type: z.string() }))
    const chartOf = async (id: string): Promise<string> => {
      const file = OfficePackage.open(await given(boss, id))
      return file.text(file.paths.find((path) => path.includes('/charts/chart') && path.endsWith('.xml')) ?? '') ?? ''
    }
    const sheet = await chartOf(items.find((item) => item.type === 'spreadsheet')?.id ?? ''), slides = await chartOf(items.find((item) => item.type === 'deck')?.id ?? '')
    expect(sheet).toContain('<c:barChart>')
    expect(sheet).toContain('Sheet1')
    expect(sheet).toContain('<c:v>7</c:v>')
    expect(slides).toContain('Cumulative share')
    expect(slides).toMatch(/<c:v>B<\/c:v>.*<c:v>C<\/c:v>.*<c:v>A<\/c:v>/s)
  } finally { await site.close() }
}, 60_000)
