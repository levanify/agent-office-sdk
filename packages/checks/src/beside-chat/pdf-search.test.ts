import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { sent } from '../server/changed-in-office.ts'
import { company, idIn, joins } from '../server/test-office.ts'
import { selectablePdf } from '../server/selectable-pdf.cases.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('L09 searches a rotated PDF, steps across pages and clears highlights after an edit by another reader [cap:PD-04]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: { ...current, announced: { ...current.announced, 'edit pdf insertPage': '2026-12-22' } },
  })
  try {
    const team = await company(site.office, 'needle')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Needle',
        in: team.shared,
        from: await sent(team.boss, 'Words.pdf', selectablePdf()),
      }),
    )
    const { page } = await site.as(await joins(site.office, team, 'visitor', 'viewer'), '/files/' + id, {
      width: 680,
      height: 820,
    })
    const find = page.getByRole('searchbox', { name: 'Find in PDF' })
    await find.fill('ab')
    await find.press('Enter')
    await page.getByText('1 of 3 matches', { exact: true }).waitFor()
    const highlight = page.locator('svg[aria-label="Search match"] polygon')
    await until(() => highlight.count(), 2)
    expect(await highlight.first().getAttribute('points')).toBe('56,40 56,52 36,52 36,40')
    await page.getByRole('button', { name: 'Next match' }).click()
    await until(() => highlight.first().getAttribute('points'), '56,76 56,88 36,88 36,76')
    await page.getByRole('button', { name: 'Next match' }).click()
    await page.getByRole('img', { name: 'PDF page 2 of 2' }).waitFor()
    await until(() => highlight.first().getAttribute('points'), '10,32 16,32 16,42 10,42')
    await page.getByRole('button', { name: 'Previous match' }).click()
    await page.getByRole('img', { name: 'PDF page 1 of 2' }).waitFor()
    await team.boss.edit(id, [{ edit: 'insertPage', after: null, size: { width: 180, height: 240 }, rotation: 0 }])
    await page.getByRole('img', { name: 'PDF page 1 of 3' }).waitFor()
    expect(await highlight.count()).toBe(0)
    await find.fill('ZZ')
    await find.press('Enter')
    await page.getByText('No matches', { exact: true }).waitFor()
    expect(await highlight.count()).toBe(0)
  } finally {
    await site.close()
  }
}, 240000)
