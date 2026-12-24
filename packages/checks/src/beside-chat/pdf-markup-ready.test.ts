import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { selectablePdf } from '../server/selectable-pdf.cases.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 waits for a PDF annotation undo reply before taking the next search by keyboard [cap:PD-04] [cap:PD-29] [cap:CMD-PDF-HIGHLIGHT]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: { ...current, announced: { ...current.announced, 'edit pdf highlight': '2026-12-22' } },
  })
  const delayed = Promise.withResolvers<void>()
  try {
    const team = await company(site.office, 'find')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Selection',
        in: team.shared,
        from: await sent(team.boss, 'Selection.pdf', selectablePdf()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id)
    await openTools(page)
    const { page: reader } = await site.as(await joins(site.office, team, 'reader', 'viewer'), '/files/' + id)
    await openTools(reader)
    const remote = () => reader.getByRole('img', { name: 'PDF page 1 of 2', exact: true }).getAttribute('src')
    const original = await remote()
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const query = page.getByRole('searchbox', { name: 'Find in PDF' })
    const match = page.getByText('1 of 3 matches', { exact: true })
    await query.fill('AB')
    await query.press('Enter')
    await match.waitFor()
    await button('Highlight match').click()
    await until(async () => (await remote()) !== original, true)
    let held = false
    await page.route('**/v1/undo', async (route) => {
      const response = await route.fetch()
      held = true
      await delayed.promise
      await route.fulfill({ response })
    })
    await button('Undo').click()
    await until(async () => held, true)
    await until(remote, original)
    expect(await query.isDisabled()).toBe(true)
    delayed.resolve()
    await until(() => query.isEnabled(), true)
    await query.fill('AB')
    await query.press('Enter')
    await match.waitFor()
    expect(await button('Highlight match').isEnabled()).toBe(true)
  } finally {
    delayed.resolve()
    await site.close()
  }
}, 240000)
