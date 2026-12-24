import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { sent } from '../server/changed-in-office.ts'
import { company, idIn } from '../server/test-office.ts'
import { bookmarkedPdf } from '../server/bookmarked-pdf.cases.ts'
import { Site } from './site.ts'
import { openTools, until } from './hands.ts'

it('L09 promotes a middle PDF bookmark with its children without adopting siblings and removes the old section [cap:PD-05] [cap:CMD-PDF-SET-BOOKMARKS]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: { ...current, announced: { ...current.announced, 'edit pdf setBookmarks': '2026-12-22' } },
  })
  try {
    const team = await company(site.office, 'promote')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Outline',
        in: team.shared,
        from: await sent(team.boss, 'Outline.pdf', bookmarkedPdf()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id, { width: 710, height: 850 })
    await openTools(page)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const title = (n: number) => page.getByRole('textbox', { name: 'Bookmark ' + n + ' title' })
    await button('Bookmarks').click()
    await button('Edit bookmarks').click()
    for (const [index, name] of ['Margin', 'Forecast', 'Regional'].entries()) {
      await button('Add bookmark').click()
      await title(index + 2).fill(name)
      await button('Indent bookmark ' + (index + 2)).click()
    }
    await button('Indent bookmark 3').click()
    const promote = button('Outdent bookmark 2')
    expect(await promote.isEnabled()).toBe(true)
    await promote.press('Enter')
    expect(await title(2).inputValue()).toBe('Regional')
    expect(await title(3).inputValue()).toBe('Margin')
    expect(await title(4).inputValue()).toBe('Forecast')
    await button('Remove bookmark 1').click()
    expect(await title(1).inputValue()).toBe('Margin')
    expect(await title(2).inputValue()).toBe('Forecast')
    await button('Save bookmarks').click()
    await until(async () => (await team.boss.read(id, { what: 'outline' }))['revision'], 1)
    expect((await team.boss.read(id, { what: 'object', place: 'pdf.bookmarks' }))['objects']).toMatchObject([
      { pdf: { bookmark: { title: 'Margin', depth: 0 } } },
      { pdf: { bookmark: { title: 'Forecast', depth: 1 } } },
    ])
    await button('Undo').click()
    await button('Sales (US), page 2').waitFor()
    expect(await button('Margin, page 1').count()).toBe(0)
  } finally {
    await site.close()
  }
}, 240_000)
