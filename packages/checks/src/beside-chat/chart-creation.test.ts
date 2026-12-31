import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given } from '../server/changed-in-office.ts'
import { holderOf, listIn } from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const chatPage = await builtPage('chat')

it('U01 H14 writes chat charts through an agent request and downloads native Excel and PowerPoint parts [cap:CHAT-CHART]', async () => {
  const site = await Site.open()
  try {
    await site.found()
    const table = {
      type: 'spreadsheet',
      title: 'Revenue',
      rows: [
        ['Quarter', 'Sales'],
        ['Q1', 4],
        ['Q2', 7],
      ],
      chart: 'column',
    }
    const deck = {
      type: 'deck',
      title: 'Expenses',
      slides: [
        { title: 'Cases', kind: 'pareto', labels: ['A', 'B', 'C'], series: [{ name: 'Issues', values: [2, 5, 3] }] },
        { title: 'Next steps', body: 'Investigate B' },
      ],
    }
    const creation = JSON.stringify({ reply: 'Ready', files: [table, deck] })
    const requests: object[] = []
    const address = await site.chat(chatPage, undefined, (request) => {
      const text = [
        creation,
        JSON.stringify({ reply: 'Renamed', changes: [{ index: 0, value: 'Customer issues' }] }),
        JSON.stringify({ reply: 'Quarterly sales' }),
        JSON.stringify({ reply: 'Title updated', changes: [{ index: 0, value: 'Sales by quarter' }] }),
      ][requests.length]
      requests.push(request)
      return Promise.resolve(
        Response.json({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text }] }] }),
      )
    })
    const boss = holderOf(
      site.office,
      await (await fetch(`${address}/office-token`, { method: 'POST', headers: { origin: address } })).text(),
    )
    const { page } = await site.window()
    await page.goto(address)
    await page.getByLabel('Message').fill('Create a sales workbook with a column chart and a deck with a Pareto chart.')
    await page.getByRole('button', { name: 'Send', exact: true }).click()
    await page.getByText('Ready', { exact: true }).first().waitFor({ timeout: 15000 })
    expect(requests).toMatchObject([{ model: 'gpt-6.2-sol', store: false }])
    const items = listIn(
      await boss.do('search', {}),
      'results',
      Schema.Struct({ id: Schema.String, type: Schema.String }),
    )
    const chartOf = async (id: string): Promise<string> => {
      const file = OfficePackage.open(await given(boss, id))
      return file.text(file.paths.find((path) => path.includes('/charts/chart') && path.endsWith('.xml')) ?? '') ?? ''
    }
    const sheet = await chartOf(items.find((item) => item.type === 'spreadsheet')?.id ?? ''),
      slides = await chartOf(items.find((item) => item.type === 'deck')?.id ?? '')
    expect(sheet).toContain('<c:barChart>')
    expect(sheet).toContain('Sheet1')
    expect(sheet).toContain('<c:v>7</c:v>')
    expect(slides).toContain('Cumulative share')
    expect(slides).toMatch(/<c:v>B<\/c:v>.*<c:v>C<\/c:v>.*<c:v>A<\/c:v>/s)
    await page
      .getByLabel('Chat')
      .locator('.ao-card', { has: page.getByText('Expenses', { exact: true }) })
      .first()
      .click()
    const canvas = page.locator('.ao-slide-scroll')
    await canvas.click({ timeout: 8000 })
    await page.getByLabel('Selection access').selectOption('edit')
    await page.getByLabel('Message').fill('Rename the selected chart to Customer issues.')
    await page.getByRole('button', { name: 'Send', exact: true }).click()
    await page.getByText('Renamed', { exact: true }).waitFor({ timeout: 10000 })
    expect(JSON.stringify(requests[1])).toContain('Cumulative share')
    expect(JSON.stringify(requests[1])).not.toContain('Investigate B')
    const id = items.find((item) => item.type === 'deck')?.id ?? ''
    expect(await chartOf(id)).toContain('Customer issues')
    await page
      .getByLabel('Chat')
      .locator('.ao-card', { has: page.getByText('Revenue', { exact: true }) })
      .first()
      .click()
    await page.getByRole('grid').waitFor()
    await page.locator('.ao-grid-scroll').click({ position: { x: 130, y: 193 } })
    await page.locator('.agent-selection').getByText('Sheet1!Chart 1', { exact: true }).waitFor({ timeout: 10000 })
    const access = page.getByLabel('Selection access')
    const ask = async (mode: string, question: string, answer: string): Promise<void> => {
      expect(await page.locator('.agent-selection span').innerText()).toBe('Sheet1!Chart 1')
      await access.selectOption(mode)
      expect(await access.inputValue()).toBe(mode)
      await page.getByLabel('Message').fill(question)
      expect(await access.inputValue()).toBe(mode)
      await page.getByRole('button', { name: 'Send', exact: true }).click()
      await page.getByText(answer, { exact: true }).first().waitFor({ timeout: 10000 })
      expect(await access.inputValue()).toBe('none')
    }
    const workbook = items.find((item) => item.type === 'spreadsheet')?.id ?? ''
    await ask('read', 'Describe this chart.', 'Quarterly sales')
    expect(JSON.stringify(requests[2])).toContain('Q2')
    expect(JSON.stringify(requests[2])).not.toContain('Customer issues')
    expect(await chartOf(workbook)).toEqual(sheet)
    await ask('edit', 'Use Sales by quarter for the title.', 'Title updated')
    expect(await chartOf(workbook)).toContain('Sales by quarter')
    await page.getByRole('button', { name: 'Undo all of this' }).last().click()
    await until(() => chartOf(workbook), sheet, 10)
  } finally {
    await site.close()
  }
}, 60_000)
