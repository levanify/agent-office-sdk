import { Buffer } from 'node:buffer'
import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { joins } from '../server/test-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

function archive() {
  const labels = ['Name', 'Region', 'Note', 'Project', 'Manager', 'Flag', 'Currency', 'Budget', 'Invoice', 'Payment']
  const fields = labels.map((label, i) => ({ id: 'f_' + String(i + 1), label, required: false, kind: 'text' }))
  const definition = { id: 't_1', label: 'Members', fields }
  const rows = Array.from({ length: 2000 }, (_, i) => {
    const number = String(i + 1).padStart(4, '0')
    const data = ['Member ' + number, i % 2 === 0 ? 'East' : 'West', 'Original']
    return {
      id: 'r_' + number,
      values: fields.map(({ id: field }, column) => ({ field, display: data[column] ?? null })),
    }
  })
  return Buffer.from(JSON.stringify({ version: 1, title: 'Roster', tables: [{ definition, rows }] }))
}
it('U02 T01 edits a scrolled roster and restores private columns independently of row sorting [cap:RT-19] [cap:RT-32]', async () => {
  const current = await ownList()
  const site = await Site.open({
    contactTables: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit records createTable': '2026-12-21',
        'edit records setField': '2026-12-21',
      },
    },
  })
  try {
    const company = await site.found()
    const { page, problems } = await site.as(company.boss, '/folders/' + company.shared)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('New').first().click()
    const [chooser] = await Promise.all([
      page.waitForEvent('filechooser'),
      page.getByRole('menuitem', { name: 'Upload files', exact: true }).click(),
    ])
    await chooser.setFiles({ name: 'Roster.records', mimeType: 'application/json', buffer: archive() })
    const editor = page.getByRole('region', { name: 'Contact tables' })
    const grid = editor.getByRole('table', { name: 'Members' })
    await grid.waitFor()
    expect(await grid.getAttribute('aria-rowcount')).toBe('2001')
    expect(await grid.locator('tbody tr').count()).toBeLessThan(100)
    const viewport = editor.getByRole('region', { name: 'Grid rows' })
    await viewport.evaluate((box) => {
      box.scrollTop = box.scrollHeight * 0.6
      box.scrollLeft = 300
    })
    await button('Edit Member 1204').waitFor()
    const before = await viewport.evaluate((box) => box.scrollTop)
    expect(before).toBeGreaterThan(1000)
    await button('Edit Member 1204').click()
    await editor.getByLabel('Note', { exact: true }).fill('Revised')
    await button('Save contact').click()
    await saved(page)
    await grid.getByText('Revised', { exact: true }).waitFor()
    expect(await viewport.evaluate((box) => box.scrollTop)).toBe(before)
    await button('Columns').click()
    await button('New view').click()
    await editor.getByLabel('Show Note', { exact: true }).uncheck()
    await button('Move Region left').click()
    await editor.getByLabel('Frozen columns', { exact: true }).selectOption('1')
    await button('Done').click()
    const headers = () => grid.locator('thead th').allTextContents()
    const first = () => grid.locator('thead th').nth(1)
    expect((await headers())[1]).toContain('Region')
    expect(await grid.getByRole('columnheader', { name: 'Note', exact: true }).count()).toBe(0)
    const left = await first().evaluate((el) => el.getBoundingClientRect().left)
    await viewport.evaluate((box) => {
      box.scrollLeft = 500
    })
    expect(await first().evaluate((el) => el.getBoundingClientRect().left)).toBe(left)
    await grid.getByTitle('Sort Region').click()
    await grid.getByTitle('Sort Name').click()
    await grid.getByTitle('Sort Name').click()
    await viewport.evaluate((box) => {
      box.scrollTop = 0
    })
    await until(
      async () => grid.locator('tbody tr[aria-rowindex]').first().locator('td').nth(2).innerText(),
      'Member 1999',
    )
    await page.reload()
    await grid.waitFor()
    expect((await headers())[1]).toContain('Region')
    expect(await grid.getByRole('columnheader', { name: 'Note', exact: true }).count()).toBe(0)
    await editor.getByLabel('Grid view', { exact: true }).selectOption({ label: 'View 1' })
    expect((await headers())[1]).toContain('Name')
    expect(await grid.getByRole('columnheader', { name: 'Note', exact: true }).count()).toBe(1)
    const viewer = await site.as(await joins(site.office, company, 'reader', 'viewer'), new URL(page.url()).pathname)
    await viewer.page.getByRole('table', { name: 'Members' }).waitFor()
    expect(await viewer.page.getByRole('columnheader', { name: 'Note', exact: true }).count()).toBe(1)
    expect(await viewer.page.getByRole('button', { name: /^Edit Member / }).count()).toBe(0)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
