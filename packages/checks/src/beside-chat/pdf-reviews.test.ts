import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { selectablePdf } from '../server/selectable-pdf.cases.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 shows PDF review history and restores an earlier state with separate commenter and viewer controls [cap:PD-34] [cap:CMD-PDF-REPLY-ANNOTATION] [cap:CMD-PDF-REVIEW-ANNOTATION]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit pdf stamp': '2026-12-22',
        'edit pdf replyAnnotation': '2026-12-22',
        'edit pdf reviewAnnotation': '2026-12-22',
      },
    },
  })
  try {
    const team = await company(site.office, 'proofing')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Draft',
        in: team.shared,
        from: await sent(team.boss, 'Draft.pdf', selectablePdf()),
      }),
    )
    await team.boss.edit(id, [
      {
        edit: 'stamp',
        page: 1,
        revision: 0,
        template: 'DRAFT',
        date: '2024-02-29',
        box: { x: 5, y: 4, width: 76, height: 24 },
      },
    ])
    const url = '/files/' + id
    const { page } = await site.as(team.boss, url)
    const { page: reviewer } = await site.as(await joins(site.office, team, 'Sam', 'commenter'), url, {
      width: 540,
      height: 800,
    })
    const { page: viewer } = await site.as(await joins(site.office, team, 'Pat', 'viewer'), url)
    const button = (who: typeof page, name: string) => who.getByRole('button', { name, exact: true })
    const state = (who: typeof page) => who.getByLabel('Review state for a_1')
    const reply = (who: typeof page) => who.getByLabel('Reply to a_1')
    const status = (who: typeof page, text: string) => who.getByText('stamp a_1 · ' + text, { exact: true }).waitFor()
    for (const who of [page, reviewer, viewer]) {
      await openTools(who)
      await button(who, 'Review annotations').click()
      await status(who, 'open')
    }
    expect(await reply(viewer).count()).toBe(0)
    expect(await state(viewer).count()).toBe(0)
    expect(await state(reviewer).count()).toBe(0)
    await reply(reviewer).fill('Check <amount>')
    await button(reviewer, 'Reply to a_1').click()
    const message = (who: typeof page) => who.getByText('Check <amount>', { exact: true })
    await message(page).waitFor()
    await message(viewer).waitFor()
    await button(reviewer, 'Undo').click()
    await until(() => message(viewer).count(), 0)
    await button(reviewer, 'Redo').click()
    await message(page).waitFor()
    for (const value of ['accepted', 'resolved', 'accepted']) {
      await state(page).selectOption(value)
      await button(page, 'Change state of a_1').click()
      await status(viewer, value)
      await status(page, value)
    }
    await viewer.reload()
    await openTools(viewer)
    await button(viewer, 'Review annotations').click()
    await status(viewer, 'accepted')
    await message(viewer).waitFor()
    expect(await viewer.getByText('Sam', { exact: true }).count()).toBe(1)
    expect(await viewer.getByText('resolved → accepted', { exact: true }).count()).toBe(1)
  } finally {
    await site.close()
  }
}, 240000)
