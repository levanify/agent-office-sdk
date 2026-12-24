import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { selectablePdf } from '../server/selectable-pdf.cases.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 applies PDF markup to a rotated search match and verifies print, reload and undo with a second viewer [cap:PD-29] [cap:PD-30] [cap:PD-31] [cap:CMD-PDF-HIGHLIGHT] [cap:CMD-PDF-UNDERLINE] [cap:CMD-PDF-STRIKE]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit pdf highlight': '2026-12-22',
        'edit pdf underline': '2026-12-22',
        'edit pdf strike': '2026-12-22',
      },
    },
  })
  try {
    const team = await company(site.office, 'proofing')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Proofs',
        in: team.shared,
        from: await sent(team.boss, 'Proofs.pdf', selectablePdf()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id)
    await openTools(page)
    const { page: viewer } = await site.as(await joins(site.office, team, 'reader', 'viewer'), '/files/' + id, {
      width: 560,
      height: 800,
    })
    await openTools(viewer)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const search = async (who: typeof page) => {
      const query = who.getByRole('searchbox', { name: 'Find in PDF' })
      await query.fill('AB')
      await query.press('Enter')
      await who.getByText('1 of 3 matches', { exact: true }).waitFor()
    }
    const image = (who: typeof page) =>
      who.getByRole('img', { name: 'PDF page 1 of 2', exact: true }).getAttribute('src')
    const remote = () => image(viewer)
    const original = await remote()
    await search(viewer)
    expect(
      await viewer.getByRole('button', { name: /Highlight match|Underline match|Strike through match/ }).count(),
    ).toBe(0)
    const preview = async () => {
      await viewer.getByRole('button', { name: 'Layers', exact: true }).click()
      await viewer.getByRole('checkbox', { name: 'Print preview', exact: true }).check()
    }
    let last = original
    for (const name of ['Highlight match', 'Underline match', 'Strike through match']) {
      await search(page)
      await button(name).click()
      await until(async () => (await remote()) !== last, true)
      const changed = await remote()
      await button('Undo').click()
      await until(remote, last)
      await button('Redo').click()
      await until(remote, changed)
      last = changed
    }
    await page.reload()
    await openTools(page)
    await until(() => image(page), last)
    await preview()
    await until(remote, last)
    expect(last).not.toBe(original)
  } finally {
    await site.close()
  }
}, 240000)
