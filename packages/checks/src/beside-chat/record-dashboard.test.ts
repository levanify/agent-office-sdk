import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { idIn, joins } from '../server/test-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

it('U02 F09 keeps a private chart and metric in sync through filtering, revision and undo [cap:RT-35] [cap:RT-36] [cap:RT-37]', async () => {
  const current = await ownList()
  const site = await Site.open({
    contactTables: true,
    scalarFields: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit records createTable': '2026-12-21',
        'edit records addRecord': '2026-12-21',
        'edit records setField': '2026-12-21',
      },
    },
  })
  try {
    const company = await site.found()
    const { boss, shared } = company
    const id = idIn(await boss.do('create', { type: 'records', in: shared, title: 'Time' }))
    const { page, problems } = await site.as(boss, '/files/' + id)
    const editor = page.getByRole('region', { name: 'Contact tables' })
    const button = (name: string) => editor.getByRole('button', { name, exact: true })
    const input = (name: string) => editor.getByLabel(name, { exact: true })
    await button('New table').click()
    await input('Table name').fill('Time')
    await input('Field 2 name').fill('Paid')
    await input('Field 2 type').selectOption('flag')
    await input('Field 3 name').fill('Elapsed')
    await input('Field 3 type').selectOption('duration')
    await button('Remove field 4').click()
    await button('Create table').click()
    await saved(page)
    const add = async (name: string, time: string, paid: string) => {
      await button('Add contact').click()
      await input('Name').fill(name)
      await input('Paid').selectOption(paid)
      await input('Elapsed').fill(time)
      await button('Save contact').click()
      await saved(page)
    }
    await add('A', '25:10:00', '')
    await add('B', '24:01:03', '')
    await add('C', '1:00:00', 'false')
    const watch = await site.as(await joins(site.office, company, 'watch', 'viewer'), '/files/' + id)
    const viewer = watch.page.getByRole('region', { name: 'Contact tables' })
    const press = (name: string) => viewer.getByRole('button', { name, exact: true }).click()
    const option = (name: string) => viewer.getByLabel(name, { exact: true })
    await press('Group')
    await option('Group by Paid').check()
    await option('Total duration').selectOption({ label: 'Elapsed' })
    await press('Apply grouping')
    await press('Dashboard')
    await press('Show dashboard')
    const report = viewer.getByRole('region', { name: 'Record dashboard' })
    const metric = report.getByRole('group', { name: 'Metric' })
    const bars = report.getByRole('figure', { name: 'Group totals' })
    await report.waitFor()
    expect(await metric.innerText()).toContain('50:11:03')
    expect(await metric.innerText()).toContain('3 records')
    expect(await bars.innerText()).toContain('49:11:03')
    expect(await bars.innerText()).toContain('1:00:00')
    expect(await editor.getByRole('region', { name: 'Record dashboard' }).count()).toBe(0)
    await press('Filter')
    await option('Filter field 1').selectOption({ label: 'Paid' })
    await option('Filter value 1').selectOption({ label: 'Unset' })
    await press('Apply filters')
    expect(await metric.innerText()).toContain('2 records')
    expect(await metric.innerText()).toContain('49:11:03')
    expect(await bars.innerText()).not.toContain('1:00:00')
    expect(await viewer.getByRole('button', { name: 'View C', exact: true }).count()).toBe(0)
    await button('Edit A').click()
    await input('Elapsed').fill('27:10:00')
    await button('Save contact').click()
    await saved(page)
    await until(async () => (await metric.innerText()).includes('51:11:03'), true)
    expect(await bars.innerText()).toContain('51:11:03')
    await button('Undo').click()
    await until(async () => (await metric.innerText()).includes('49:11:03'), true)
    expect(await bars.innerText()).toContain('49:11:03')
    await press('Clear filters')
    await option('Elapsed units').selectOption('days')
    expect(await metric.innerText()).toContain('2d 02:11:03')
    expect(await bars.innerText()).toContain('2d 01:11:03')
    await press('Dashboard')
    await option('Metric first').check()
    await press('Show dashboard')
    expect(await report.locator('figure, [role=group]').first().getAttribute('aria-label')).toBe('Metric')
    await press('Dashboard')
    await option('Bar chart').uncheck()
    await press('Show dashboard')
    expect(await bars.count()).toBe(0)
    expect(await metric.innerText()).toContain('3 records')
    await press('Clear groups')
    expect(await report.count()).toBe(0)
    expect([...problems, ...watch.problems].filter((msg) => !msg.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
