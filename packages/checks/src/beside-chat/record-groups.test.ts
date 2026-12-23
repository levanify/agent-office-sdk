import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { idIn } from '../server/test-office.ts'
import { saved } from './hands.ts'
import { Site } from './site.ts'

it('U02 F09 revises a multi-day duration and reconciles grouped elapsed units in the browser [cap:RT-10] [cap:RT-33]', async () => {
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
    const { boss, shared } = await site.found()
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
    await button('Group').click()
    await input('Group by Paid').check()
    await input('Total duration').selectOption({ label: 'Elapsed' })
    await button('Apply grouping').click()
    const first = editor.getByRole('row').filter({ has: page.getByRole('button', { name: 'Edit A', exact: true }) })
    const other = editor.getByRole('row').filter({ has: page.getByRole('button', { name: 'Edit C', exact: true }) })
    expect(await first.innerText()).toContain('49:11:03')
    expect(await other.innerText()).toContain('1:00:00')
    await input('Elapsed units').selectOption('days')
    expect(await first.innerText()).toContain('2d 01:11:03')
    await button('Edit A').click()
    await input('Elapsed').fill('27:60:00')
    await button('Save contact').click()
    expect(await editor.getByRole('alert').innerText()).toContain('Elapsed')
    await input('Elapsed').fill('27:10:00')
    await button('Save contact').click()
    await saved(page)
    expect(await first.innerText()).toContain('2d 03:11:03')
    await button('Undo').click()
    await saved(page)
    await input('Elapsed units').selectOption('seconds')
    expect(await first.innerText()).toContain('177063 s')
    await button('Clear groups').click()
    expect(await first.innerText()).not.toContain('177063 s')
    await page.waitForURL((url) => /^t_[A-Za-z0-9]+$/.test(url.searchParams.get('place') ?? ''))
    await page.reload()
    await button('Edit A').click()
    expect(await input('Elapsed').inputValue()).toBe('25:10:00')
    await button('Cancel').click()
    await add('Large', '2501999792983:00:00', '')
    await button('Group').click()
    await input('Group by Paid').check()
    await input('Total duration').selectOption({ label: 'Elapsed' })
    await button('Apply grouping').click()
    expect(await editor.getByRole('alert').innerText()).toContain('Reduce the duration total')
    expect(await button('Clear groups').count()).toBe(1)
    await button('Clear groups').click()
    expect(await button('Edit Large').count()).toBe(1)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
