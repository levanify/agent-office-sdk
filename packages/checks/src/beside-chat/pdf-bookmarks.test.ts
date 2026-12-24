import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { sent } from '../server/changed-in-office.ts'
import { company, idIn, joins } from '../server/test-office.ts'
import { bookmarkedPdf } from '../server/bookmarked-pdf.cases.ts'
import { Site } from './site.ts'
import { openTools, until } from './hands.ts'
it('L09 navigates duplicated PDF bookmarks, moves sections and undoes a shared outline with viewer access [cap:PD-05] [cap:CMD-PDF-SET-BOOKMARKS]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: { ...current, announced: { ...current.announced, 'edit pdf setBookmarks': '2026-12-22' } },
  })
  try {
    const team = await company(site.office, 'book')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Outline',
        in: team.shared,
        from: await sent(team.boss, 'Outline.pdf', bookmarkedPdf()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id)
    await openTools(page)
    const { page: viewer } = await site.as(await joins(site.office, team, 'guest', 'viewer'), '/files/' + id, {
      width: 660,
      height: 860,
    })
    await openTools(viewer)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const view = (name: string) => viewer.getByRole('button', { name, exact: true })
    await view('Bookmarks').click()
    await view('Sales (US), page 2').click()
    await viewer.getByRole('img', { name: 'PDF page 2 of 2' }).waitFor()
    expect(await view('Edit bookmarks').count()).toBe(0)
    await button('Bookmarks').click()
    await button('Edit bookmarks').click()
    const name = (n: number) => page.getByRole('textbox', { name: 'Bookmark ' + n + ' title' })
    const target = (n: number) => page.getByRole('spinbutton', { name: 'Bookmark ' + n + ' page' })
    await name(1).fill('Sales')
    await button('Add bookmark').click()
    await name(2).fill('Margin')
    await target(2).fill('2')
    await button('Indent bookmark 2').click()
    await button('Add bookmark').click()
    await name(3).fill('Sales')
    await target(3).fill('1')
    await button('Move bookmark 1 down').click()
    expect(await target(1).inputValue()).toBe('1')
    expect(await name(3).inputValue()).toBe('Margin')
    await button('Save bookmarks').click()
    await until(async () => (await team.boss.read(id, { what: 'outline' }))['revision'], 1)
    await view('Sales, page 1').click()
    await viewer.getByRole('img', { name: 'PDF page 1 of 2' }).waitFor()
    await view('Sales, page 2').click()
    await viewer.getByRole('img', { name: 'PDF page 2 of 2' }).waitFor()
    await button('Undo').click()
    await view('Sales (US), page 2').waitFor()
    expect(await view('Sales, page 1').count()).toBe(0)
    await button('Redo').click()
    await view('Margin, page 2').waitFor()
  } finally {
    await site.close()
  }
}, 240000)
