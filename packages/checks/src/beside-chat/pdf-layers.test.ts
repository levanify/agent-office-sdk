import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { sent } from '../server/changed-in-office.ts'
import { company, idIn, joins } from '../server/test-office.ts'
import { layeredPdf } from '../server/layered-pdf.cases.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'
it('L09 changes the PDF screen and print layers while a viewer sees live order, locks and undo [cap:PD-07] [cap:CMD-PDF-SET-LAYER]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: { ...current, announced: { ...current.announced, 'edit pdf setLayer': '2026-12-22' } },
  })
  try {
    const team = await company(site.office, 'layers')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Proof',
        in: team.shared,
        from: await sent(team.boss, 'Proof.pdf', layeredPdf()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id)
    await openTools(page)
    const { page: viewer } = await site.as(await joins(site.office, team, 'watch', 'viewer'), '/files/' + id, {
      width: 560,
      height: 760,
    })
    await openTools(viewer)
    const button = (tab: typeof page, name: string) => tab.getByRole('button', { name, exact: true })
    const choice = (tab: typeof page, name: string) => tab.getByRole('checkbox', { name, exact: true })
    const image = () => viewer.getByRole('img', { name: 'PDF page 1 of 1', exact: true }).getAttribute('src')
    const before = await image()
    expect(before).toContain('data:image/png')
    await button(viewer, 'Layers').click()
    await button(page, 'Layers').click()
    expect(await choice(viewer, 'Show Detail').isDisabled()).toBe(true)
    expect(await choice(page, 'Print Stamp').isDisabled()).toBe(true)
    expect(await choice(page, 'Show Detail').isChecked()).toBe(false)
    await choice(viewer, 'Print preview').check()
    await until(async () => (await image()) !== before, true)
    const printed = await image()
    await choice(page, 'Show Detail').check()
    await until(() => choice(viewer, 'Show Detail').isChecked(), true)
    await choice(page, 'Print Detail').uncheck()
    await until(() => choice(viewer, 'Print Detail').isChecked(), false)
    await choice(page, 'Show Proof').uncheck()
    await until(() => choice(viewer, 'Show Proof').isChecked(), false)
    await choice(page, 'Print Proof').check()
    await until(() => image(), before)
    await choice(viewer, 'Print preview').uncheck()
    await until(() => image(), printed)
    await button(page, 'Move Detail up').click()
    const first = () => viewer.getByRole('region', { name: 'PDF layers' }).getByRole('listitem').first().innerText()
    await until(async () => (await first()).includes('Detail'), true)
    await button(page, 'Undo').click()
    await until(async () => (await first()).includes('Proof'), true)
    await button(page, 'Redo').click()
    await until(async () => (await first()).includes('Detail'), true)
    await page.reload()
    await openTools(page)
    await button(page, 'Layers').click()
    expect(await choice(page, 'Show Proof').isChecked()).toBe(false)
    expect(await choice(page, 'Print Proof').isChecked()).toBe(true)
  } finally {
    await site.close()
  }
}, 240000)
