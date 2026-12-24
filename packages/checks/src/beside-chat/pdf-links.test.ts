import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { sent } from '../server/changed-in-office.ts'
import { company, idIn, joins } from '../server/test-office.ts'
import { linkedPdf } from '../server/linked-pdf.cases.ts'
import { Site } from './site.ts'
import { openTools, until } from './hands.ts'

it('L09 follows a rotated PDF link by pointer and keyboard as another editor retargets and undoes it [cap:PD-06] [cap:CMD-PDF-SET-LINK-TARGET]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: { ...current, announced: { ...current.announced, 'edit pdf setLinkTarget': '2026-12-22' } },
  })
  try {
    const team = await company(site.office, 'links')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Links',
        in: team.shared,
        from: await sent(team.boss, 'Links.pdf', linkedPdf()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id)
    await openTools(page)
    const { page: viewer } = await site.as(await joins(site.office, team, 'reader', 'viewer'), '/files/' + id, {
      width: 710,
      height: 810,
    })
    await openTools(viewer)
    const see = (name: string) => viewer.getByRole('button', { name, exact: true })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const first = viewer.getByRole('img', { name: 'PDF page 1 of 3' })
    await see('Link 1 to page 2').waitFor()
    expect(await see('Edit links').count()).toBe(0)
    const box = await first.boundingBox()
    if (box === null) throw Error('Missing page')
    await viewer.mouse.click(box.x + box.width / 2, box.y + box.height / 4)
    await viewer.getByRole('img', { name: 'PDF page 2 of 3' }).waitFor()
    await see('Back in PDF').click()
    await button('Edit links').click()
    await page.getByRole('spinbutton', { name: 'Link 1 destination page' }).fill('3')
    await button('Save link 1').click()
    await until(async () => (await team.boss.read(id, { what: 'outline' }))['revision'], 1)
    await see('Link 1 to page 3').press('Enter')
    await viewer.getByRole('img', { name: 'PDF page 3 of 3' }).waitFor()
    await see('Back in PDF').click()
    await button('Undo').click()
    await see('Link 1 to page 2').waitFor()
    await button('Redo').click()
    await see('Link 1 to page 3').waitFor()
  } finally {
    await site.close()
  }
}, 240_000)
