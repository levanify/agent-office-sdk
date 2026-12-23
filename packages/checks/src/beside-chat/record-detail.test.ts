import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { idIn, joins } from '../server/test-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

it('U02 R01 reopens independent detail sections and edits only the included fields [cap:RT-39] [cap:RT-39-EXT]', async () => {
  const current = await ownList()
  const announcements = Object.fromEntries(
    ['createTable', 'addRecord', 'setField', 'deleteRecord'].map((name) => ['edit records ' + name, '2026-12-21']),
  )
  const site = await Site.open({
    contactTables: true,
    announced: { ...current, announced: { ...current.announced, ...announcements } },
  })
  try {
    const company = await site.found()
    const { boss, shared } = company
    const id = idIn(await boss.do('create', { type: 'records', in: shared, title: 'People' }))
    const { page, problems } = await site.as(boss, '/files/' + id)
    const editor = page.getByRole('region', { name: 'Contact tables' })
    const button = (name: string) => editor.getByRole('button', { name, exact: true })
    const input = (name: string) => editor.getByLabel(name, { exact: true })
    const details = editor.getByRole('complementary', { name: 'Contact details' })
    const order = () =>
      details.getByRole('textbox').evaluateAll((items) => items.map((item) => item.getAttribute('aria-label')))
    await button('New table').click()
    await button('Create table').click()
    await saved(page)
    await button('Add contact').click()
    await input('Name').fill('Pat')
    await input('Email').fill('test@example.org')
    await input('Website').fill('https://example.org/omit')
    await button('Save contact').click()
    await saved(page)
    await button('Columns').click()
    await button('New view').click()
    await input('Show Phone').uncheck()
    await button('Done').click()
    await button('Edit Pat').click()
    expect(await order()).toEqual(['Name', 'Email', 'Website'])
    await button('Cancel').click()
    await button('Details').click()
    await input('Section 1 name').fill('Identity')
    await button('Move Email up').click()
    await input('Section for Website').selectOption('hidden')
    await button('Add section').click()
    await input('Section 2 name').fill('Identity')
    await input('Section for Phone').selectOption('1')
    await button('Save layout').click()
    expect(await editor.getByRole('alert').innerText()).toContain('distinct')
    await input('Section 2 name').fill('Call')
    await button('Save layout').click()
    await button('Edit Pat').click()
    expect(await order()).toEqual(['Email', 'Name', 'Phone'])
    expect(await details.getByRole('heading', { level: 3 }).allTextContents()).toEqual(['Identity', 'Call'])
    expect(await input('Website').count()).toBe(0)
    await input('Email').fill('updated@example.org')
    await button('Save contact').click()
    await saved(page)
    await editor.getByText('https://example.org/omit', { exact: true }).first().waitFor()
    await button('Edit Pat').click()
    await page.waitForURL((url) => url.searchParams.get('place')?.includes('/r_') === true)
    await page.reload()
    await details.waitFor()
    expect(await order()).toEqual(['Email', 'Name', 'Phone'])
    expect(await input('Email').inputValue()).toBe('updated@example.org')
    const view = await site.as(
      await joins(site.office, company, 'reader', 'viewer'),
      new URL(page.url()).pathname + new URL(page.url()).search,
    )
    const other = view.page.getByRole('complementary', { name: 'Contact details' })
    await other.waitFor()
    expect(await other.getByLabel('Website', { exact: true }).inputValue()).toBe('https://example.org/omit')
    expect(await other.getByLabel('Name', { exact: true }).isDisabled()).toBe(true)
    await button('Cancel').click()
    await input('Grid view').selectOption('0')
    await button('Edit Pat').click()
    expect(await order()).toEqual(['Name', 'Email', 'Phone', 'Website'])
    await button('Cancel').click()
    await input('Grid view').selectOption('1')
    await button('Details').click()
    await button('Follow columns').click()
    await button('Edit Pat').click()
    await until(order, ['Name', 'Email', 'Website'])
    await button('Cancel').click()
    await button('Add contact').click()
    expect(await input('Phone').count()).toBe(1)
    expect([...problems, ...view.problems].filter((msg) => !msg.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
