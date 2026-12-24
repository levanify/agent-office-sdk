import { ownList } from '@office/server'
import { it, expect } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { importedPdf } from '../server/imported-pdf.cases.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'
it('L09 reviews imported PDF text with another reader, replaces next and all, and restores both pages [cap:PD-11] [cap:PD-12] [cap:PD-12-EXT] [cap:CMD-PDF-EDIT-TEXT] [cap:CMD-PDF-REPLACE-TEXT]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: { ...current.announced, 'edit pdf editText': '2026-12-22', 'edit pdf replaceText': '2026-12-22' },
    },
  })
  try {
    const team = await company(site.office, 'imports')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Imports',
        in: team.shared,
        from: await sent(team.boss, 'Imports.pdf', importedPdf()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id)
    await openTools(page)
    const { page: viewer } = await site.as(await joins(site.office, team, 'read', 'viewer'), '/files/' + id, {
      width: 570,
      height: 800,
    })
    await openTools(viewer)
    const button = (who: typeof page, name: string) => who.getByRole('button', { name, exact: true })
    const field = (name: string) => page.getByRole('textbox', { name, exact: true })
    const original = (who: typeof page) => who.getByRole('textbox', { name: 'Imported run', exact: true })
    const shown = async (expected: string) => until(() => original(viewer).inputValue(), expected)
    const shownToBoth = async (expected: string) => {
      for (const who of [viewer, page]) await until(() => original(who).inputValue(), expected)
    }
    for (const who of [page, viewer]) await button(who, 'Imported text').click()
    await shown('AB AB ab')
    expect(await original(viewer).isEditable()).toBe(false)
    expect(await button(viewer, 'Edit range').count()).toBe(0)
    expect(await button(viewer, 'Replace all').count()).toBe(0)
    await page.getByRole('spinbutton', { name: 'Start offset' }).fill('0')
    await page.getByRole('spinbutton', { name: 'End offset' }).fill('2')
    await field('New characters').fill('X')
    await button(page, 'Edit range').click()
    await page
      .getByRole('alert')
      .filter({ hasText: /character count/ })
      .waitFor()
    await field('New characters').fill('XY')
    await button(page, 'Edit range').click()
    await shownToBoth('XY AB ab')
    const preview = async (policy: string, replacement: string) => {
      await field('Find imported text').fill('AB')
      await field('Replace with').fill(replacement)
      await button(page, 'Preview ' + policy).click()
    }
    await preview('next', 'CD')
    await page.getByText('Page 1 · 3–5 · AB · Courier 10 pt · 12 pt wide', { exact: true }).waitFor()
    await page.getByRole('img', { name: 'Search match' }).waitFor()
    await button(page, 'Replace next').click()
    await shownToBoth('XY CD ab')
    await preview('all', 'EF')
    await page.getByText('Page 1 · 6–8 · ab · Courier 10 pt · 12 pt wide', { exact: true }).waitFor()
    await page.getByText('Page 2 · 0–2 · AB · Courier 10 pt · 12 pt wide', { exact: true }).waitFor()
    await field('Replace with').fill('ZZ')
    expect(await button(page, 'Replace all').count()).toBe(0)
    await preview('all', 'EF')
    await button(page, 'Replace all').click()
    await shown('XY CD EF')
    await button(viewer, 'Show page 2').click()
    await shown('EF BA')
    await button(page, 'Undo').click()
    await shown('AB BA')
    await button(page, 'Redo').click()
    await shown('EF BA')
    await page.reload()
    await openTools(page)
    await button(page, 'Imported text').click()
    expect(await original(page).inputValue()).toBe('XY CD EF')
    await button(viewer, 'Show page 3').click()
    await viewer.getByText('No editable imported text on this page.', { exact: true }).waitFor()
    expect(await original(viewer).count()).toBe(0)
    expect(await viewer.getByText('SECRET', { exact: false }).count()).toBe(0)
  } finally {
    await site.close()
  }
}, 240000)
