import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { sent } from '../server/changed-in-office.ts'
import { company, idIn, joins } from '../server/test-office.ts'
import { linkedPdf } from '../server/linked-pdf.cases.ts'
import { openTools } from './hands.ts'
import { Site } from './site.ts'
it('L09 creates a named PDF link and changes it to a passive web address without a viewer request [cap:PD-06] [cap:CMD-PDF-SET-PDF-LINK]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: { ...current, announced: { ...current.announced, 'edit pdf setPdfLink': '2026-12-22' } },
  })
  try {
    const team = await company(site.office, 'regions')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Regions',
        in: team.shared,
        from: await sent(team.boss, 'Regions.pdf', linkedPdf()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id)
    await openTools(page)
    const { page: viewer } = await site.as(await joins(site.office, team, 'view', 'viewer'), '/files/' + id)
    await openTools(viewer)
    const click = (name: string) => page.getByRole('button', { name, exact: true }).click()
    const see = (name: string) => viewer.getByRole('button', { name, exact: true })
    let external = 0
    await viewer.route('https://example.org/**', async (route) => {
      external++
      await route.abort()
    })
    await see('Show page 2').click()
    await click('Show page 2')
    await click('Add link')
    await page.getByRole('combobox', { name: 'Link type' }).selectOption('named')
    await page.getByRole('textbox', { name: 'Destination name' }).fill('Revenue')
    await page.getByRole('spinbutton', { name: 'Destination page' }).fill('3')
    await click('Save link region')
    await see('Revenue, page 3').click()
    await viewer.getByRole('img', { name: 'PDF page 3 of 3' }).waitFor()
    await see('Back in PDF').click()
    expect(await see('Add link').count()).toBe(0)
    await click('Edit region 1')
    await page.getByRole('combobox', { name: 'Link type' }).selectOption('web')
    await page.getByRole('textbox', { name: 'Web address' }).fill('https://example.org/report')
    await click('Save link region')
    await see('Web link 1').click()
    await see('Open https://example.org/report').waitFor()
    expect(external).toBe(0)
    await click('Undo')
    await see('Revenue, page 3').waitFor()
    expect(await see('Open https://example.org/report').count()).toBe(0)
  } finally {
    await site.close()
  }
}, 240000)
