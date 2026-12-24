import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { placedPdf } from '../server/placed-pdf.cases.ts'
import { sent } from '../server/changed-in-office.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 previews and assigns Bates labels while a viewer watches [cap:PD-28] [cap:CMD-PDF-BATES]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit pdf bates': '2026-12-23',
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
    await openTools(page)
    const other = await site.as(await joins(site.office, team, 'viewer', 'viewer'), '/files/' + id, {
      width: 600,
      height: 800,
    })
    await openTools(other.page)
    const first = other.page.getByRole('img', { name: 'PDF page 1 of 2' })
    const src = await first.getAttribute('src')

    const button = (name: string) => page.getByRole('button', { name, exact: true })

    const action = button('Bates numbering')
    const open = async () => {
      await until(() => action.isEnabled(), true)
      await action.press('Enter')
      await page.getByRole('region', { name: 'PDF Bates numbering' }).waitFor()
    }
    const read = async () => (await team.boss.read(id, { what: 'outline' }))['revision']
    expect(await other.page.getByRole('button', { name: 'Bates numbering' }).count()).toBe(0)
    await open()
    await page.getByLabel('Bates prefix').fill('CASE-')
    await page.getByLabel('First number').fill('99')
    await page.getByLabel('Minimum digits').fill('4')
    await page.getByText('CASE-0099 to CASE-0100', { exact: true }).waitFor()
    await page.getByText('Next start for another file · 101', { exact: true }).waitFor()
    await button('Assign Bates labels').press('Enter')
    await until(read, 1)
    await until(async () => (await first.getAttribute('src')) !== src, true)
    const marked = await first.getAttribute('src')
    await other.page.reload()
    await openTools(other.page)
    await until(() => first.getAttribute('src'), marked)
    await open()
    await page.getByText('CASE-0099', { exact: true }).waitFor()
    await page.getByText('CASE-0100', { exact: true }).waitFor()
    expect(await button('Assign Bates labels').isDisabled()).toBe(true)
    await button('Undo').click()
    await until(read, 2)
    await until(() => first.getAttribute('src'), src)
    await button('Redo').click()
    await until(read, 3)
    await until(() => first.getAttribute('src'), marked)
    await page.reload()
    await openTools(page)
    await open()
    await page.getByText('CASE-0099', { exact: true }).waitFor()
    await page.getByText('CASE-0100', { exact: true }).waitFor()
    expect(await button('Assign Bates labels').isDisabled()).toBe(true)
    expect(await button('Undo').isDisabled()).toBe(true)
  } finally {
    await site.close()
  }
}, 180_000)
