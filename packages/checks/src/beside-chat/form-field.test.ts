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

    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const read = async () => (await team.boss.read(id, { what: 'outline' }))['revision']
    async function start(name: string, kind: string, coordinates: readonly number[]) {
      await button('Add field').press('Enter')
      await page.getByLabel('Field name', { exact: true }).fill(name)
      await page.getByRole('combobox', { name: 'Field kind', exact: true }).selectOption(kind)
      for (const [i, side] of ['Left', 'Bottom', 'Right', 'Top'].entries())
        await page.getByLabel('Widget 1 ' + side, { exact: true }).fill(String(coordinates[i]))
    }
    expect(await other.page.getByRole('button', { name: 'Add field', exact: true }).count()).toBe(0)
    await start('Name', 'text', [20, 94, 170, 114])
    await button('Create field').press('Enter')
    await until(read, 1)
    await until(async () => (await first.getAttribute('src')) !== src, true)
    await start('Consent', 'checkbox', [20, 24, 40, 44])
    await page.getByRole('combobox', { name: 'Insert before', exact: true }).selectOption({ label: 'Name' })
    await button('Create field').press('Enter')
    await until(read, 2)
    await button('Form fields').press('Enter')
    const check = page.getByRole('checkbox', { name: 'Consent', exact: true })
    const answer = page.getByRole('textbox', { name: 'Name', exact: true })
    await check.focus()
    await page.keyboard.press('Tab')
    await until(() => answer.and(page.locator(':focus')).count(), 1)
    await page.keyboard.type('Taylor')
    await button('Apply answers').press('Enter')
    await until(read, 3)
    await other.page.getByRole('button', { name: 'Form fields', exact: true }).press('Enter')
    const live = other.page.getByRole('textbox', { name: 'Name', exact: true })
    await until(() => live.inputValue(), 'Taylor')
    expect(await live.isDisabled()).toBe(true)
    await page.reload()
    await button('Form fields').press('Enter')
    await until(() => answer.inputValue(), 'Taylor')
    await check.focus()
    await page.keyboard.press('Tab')
    await until(() => answer.and(page.locator(':focus')).count(), 1)
  } finally {
    await site.close()
  }
}, 180000)
