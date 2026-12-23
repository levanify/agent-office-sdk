import type { Locator } from 'playwright-core'
import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { placedPdf } from '../server/placed-pdf.cases.ts'
import { sent } from '../server/changed-in-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('L09 authors two PDF controls and tabs through them in the chosen order [cap:PD-37] [cap:CMD-PDF-FORM-FIELD]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit pdf fill': '2026-12-23',
        'edit pdf formField': '2026-12-23',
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
        from: await sent(team.boss, 'Leaf.pdf', placedPdf()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id, { width: 1150, height: 900 })
    const other = await site.as(await joins(site.office, team, 'viewer', 'viewer'), '/files/' + id, {
      width: 600,
      height: 800,
    })
    const first = other.page.getByRole('img', { name: 'PDF page 1 of 2' })
    const src = await first.getAttribute('src')

    const isOn = (control: Locator) => until(() => control.isEnabled(), true)
    const press = async (name: string, on = page) => {
      const button = on.getByRole('button', { name, exact: true })
      await isOn(button)
      await button.press('Enter')
    }
    const read = async () => (await team.boss.read(id, { what: 'outline' }))['revision']
    async function start(name: string, kind: string, coordinates: readonly number[]) {
      await press('Add field')
      await page.getByLabel('Field name', { exact: true }).fill(name)
      await page.getByRole('combobox', { name: 'Field kind', exact: true }).selectOption(kind)
      for (const [i, side] of ['Left', 'Bottom', 'Right', 'Top'].entries())
        await page.getByLabel('Widget 1 ' + side, { exact: true }).fill(String(coordinates[i]))
    }
    expect(await other.page.getByRole('button', { name: 'Add field', exact: true }).count()).toBe(0)
    await start('Name', 'text', [20, 94, 170, 114])
    await press('Create field')
    await until(read, 1)
    await until(async () => (await first.getAttribute('src')) !== src, true)
    await start('Consent', 'checkbox', [20, 24, 40, 44])
    await page.getByRole('combobox', { name: 'Insert before', exact: true }).selectOption({ label: 'Name' })
    await press('Create field')
    await until(read, 2)
    await press('Form fields')
    const check = page.getByRole('checkbox', { name: 'Consent', exact: true })
    const answer = page.getByRole('textbox', { name: 'Name', exact: true })
    await isOn(check)
    await check.focus()
    await page.keyboard.press('Tab')
    await until(() => answer.and(page.locator(':focus')).count(), 1)
    await page.keyboard.type('Taylor')
    await press('Apply answers')
    await until(read, 3)
    await press('Form fields', other.page)
    const live = other.page.getByRole('textbox', { name: 'Name', exact: true })
    await until(() => live.inputValue(), 'Taylor')
    expect(await live.isDisabled()).toBe(true)
    await page.reload()
    await press('Form fields')
    await until(() => answer.inputValue(), 'Taylor')
    await isOn(check)
    await check.focus()
    await page.keyboard.press('Tab')
    await until(() => answer.and(page.locator(':focus')).count(), 1)
  } finally {
    await site.close()
  }
}, 180000)
