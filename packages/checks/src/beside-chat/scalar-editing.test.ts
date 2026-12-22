import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { idIn } from '../server/test-office.ts'
import { saved } from './hands.ts'
import { Site } from './site.ts'

it('U02 A02 builds, sorts and revises a scalar ledger in the browser [cap:RT-02] [cap:RT-03] [cap:RT-04] [cap:CMD-RECORDS-RENAME-OPTION]', async () => {
  const current = await ownList()
  const announced = {
    ...current,
    announced: {
      ...current.announced,
      ...Object.fromEntries(
        ['createTable', 'addRecord', 'setField', 'renameOption'].map((name) => ['edit records ' + name, '2026-12-21']),
      ),
    },
  }
  const site = await Site.open({ contactTables: true, scalarFields: true, announced })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'records', title: 'Ledger', in: shared }))
    const { page, problems } = await site.as(boss, '/files/' + id)
    const editor = page.getByRole('region', { name: 'Contact tables' })
    const button = (name: string) => editor.getByRole('button', { name, exact: true })
    const input = (name: string) => editor.getByLabel(name, { exact: true })
    await button('New table').click()
    await input('Table name').fill('Billing')
    const kinds = [
      ['Amount', 'currency'],
      ['Due', 'date'],
      ['Status', 'choice'],
      ['Paid', 'flag'],
      ['Priority', 'rating'],
      ['Mass', 'decimal'],
    ] as const
    for (const [i, [name, kind]] of kinds.entries()) {
      if (i >= 3) await button('Add field').click()
      const label = 'Field ' + String(i + 2)
      await input(label + ' name').fill(name)
      await input(label + ' type').selectOption(kind)
    }
    await input('Amount currency').fill('SGD')
    await input('Amount precision').fill('4')
    await input('Status options').fill('Open\nClosed')
    await input('Status multiple').check()
    await input('Priority maximum').fill('4')
    await input('Mass unit').fill('kg')
    await input('Mass precision').fill('5')
    await button('Create table').click()
    await saved(page)
    await button('Add contact').click()
    await input('Name').fill('North')
    await input('Amount').fill('9007199254740993.0100')
    await input('Due').fill('2028-02-29')
    await input('Status').selectOption([{ label: 'Open' }, { label: 'Closed' }])
    await input('Paid').selectOption('false')
    await input('Priority').fill('5')
    await input('Mass').fill('0.00001')
    await button('Save contact').click()
    expect(await editor.getByRole('alert').innerText()).toContain('Priority')
    await input('Priority').fill('4')
    await button('Save contact').click()
    await saved(page)
    await button('Add contact').click()
    await input('Name').fill('West')
    await input('Amount').fill('9007199254740993.0009')
    await button('Save contact').click()
    await saved(page)
    await editor.getByRole('columnheader', { name: 'Amount', exact: true }).getByTitle('Sort Amount').click()
    const table = editor.getByRole('table', { name: 'Billing' })
    expect(await table.locator('tbody tr td:nth-child(2)').allTextContents()).toEqual(['West', 'North'])
    await button('Rename Status options').click()
    await input('Option 1').fill('Pending')
    await button('Save labels').click()
    await saved(page)
    expect(await table.innerText()).toContain('Pending, Closed')
    await button('Undo').click()
    await saved(page)
    expect(await table.innerText()).toContain('Open, Closed')
    await button('Redo').click()
    await saved(page)
    await page.reload()
    await button('Edit North').click()
    expect(await input('Paid').inputValue()).toBe('false')
    expect(await input('Due').inputValue()).toBe('2028-02-29')
    expect(await input('Mass').inputValue()).toBe('0.00001')
    expect(await input('Amount').inputValue()).toBe('9007199254740993.0100')
    expect(await input('Status').locator('option:checked').allTextContents()).toEqual(['Pending', 'Closed'])
    await input('Paid').selectOption('true')
    await button('Save contact').click()
    await saved(page)
    await button('Edit West').click()
    expect(await input('Paid').inputValue()).toBe('')
    await button('Cancel').click()
    await button('Edit North').click()
    expect(await input('Paid').inputValue()).toBe('true')
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
