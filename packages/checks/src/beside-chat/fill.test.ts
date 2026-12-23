import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { formExample } from '../server/form-example.cases.ts'
import { sent } from '../server/changed-in-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('L09 fills repeated fields while preserving viewer and read-only controls [cap:PD-36] [cap:CMD-PDF-FILL]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit pdf fill': '2026-12-23',
      },
    },
  })
  try {
    const team = await company(site.office, 'leaf')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Leaf',
        in: team.shared,
        from: await sent(team.boss, 'Leaf.pdf', formExample()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id, { width: 1150, height: 900 })
    const other = await site.as(await joins(site.office, team, 'viewer', 'viewer'), '/files/' + id, {
      width: 600,
      height: 800,
    })
    const first = other.page.getByRole('img', { name: 'PDF page 1 of 2' })
    const src = await first.getAttribute('src')

    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const open = async () => {
      const action = button('Form fields')
      await until(() => action.isEnabled(), true)
      await action.press('Enter')
      await page.getByRole('region', { name: 'PDF form fields' }).waitFor()
    }
    const read = async () => (await team.boss.read(id, { what: 'outline' }))['revision']
    await open()
    const customer = page.getByRole('textbox', { name: 'Customer', exact: true })
    await until(() => customer.inputValue(), 'Original')
    expect(await page.getByRole('textbox', { name: 'Status', exact: true }).isDisabled()).toBe(true)
    expect(await page.getByRole('combobox', { name: 'Priority', exact: true }).inputValue()).toBe('Medium')
    await other.page.getByRole('button', { name: 'Form fields' }).press('Enter')
    const observed = other.page.getByRole('textbox', { name: 'Customer', exact: true })
    await until(() => observed.isDisabled(), true)
    expect(await observed.inputValue()).toBe('Original')
    expect(await other.page.getByRole('button', { name: 'Apply answers' }).count()).toBe(0)
    await customer.fill('After')
    await button('Apply answers').press('Enter')
    await until(read, 1)
    await until(async () => (await first.getAttribute('src')) !== src, true)
    await until(() => observed.inputValue(), 'After')
    await button('Undo').click()
    await until(read, 2)
    await until(() => observed.inputValue(), 'Original')
    await until(() => first.getAttribute('src'), src)
    await button('Redo').click()
    await until(read, 3)
    await until(() => observed.inputValue(), 'After')
    await page.reload()
    await open()
    await until(() => customer.inputValue(), 'After')
  } finally {
    await site.close()
  }
}, 180000)
