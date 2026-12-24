import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { sent } from '../server/changed-in-office.ts'
import { importedPdf } from '../server/imported-pdf.cases.ts'
import { company, idIn } from '../server/test-office.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 keeps what a person typed to find and replace in a PDF while a colleague edits it, and asks for a new preview [cap:PD-12] [cap:CMD-PDF-REPLACE-TEXT]', async () => {
  const current = await ownList(),
    site = await Site.open({
      pdfPages: true,
      announced: {
        ...current,
        announced: { ...current.announced, 'edit pdf editText': '2026-12-22', 'edit pdf replaceText': '2026-12-22' },
      },
    })
  try {
    const team = await company(site.office, 'imports'),
      from = await sent(team.boss, 'Imports.pdf', importedPdf()),
      id = idIn(await team.boss.do('create', { type: 'pdf', title: 'Imports', in: team.shared, from })),
      { page } = await site.as(team.boss, '/files/' + id),
      { page: colleague } = await site.as(team.boss, '/files/' + id),
      field = (name: string) => page.getByRole('textbox', { name, exact: true }),
      run = (who: typeof page) => who.getByRole('textbox', { name: 'Imported run', exact: true }),
      edit = async (text: string, shown: string) => {
        await colleague.getByRole('spinbutton', { name: 'Start offset' }).fill('0')
        await colleague.getByRole('spinbutton', { name: 'End offset' }).fill('2')
        await colleague.getByRole('textbox', { name: 'New characters', exact: true }).fill(text)
        await colleague.getByRole('button', { name: 'Edit range', exact: true }).click()
        for (const who of [colleague, page]) await until(() => run(who).inputValue(), shown)
      }
    for (const who of [page, colleague]) {
      await openTools(who)
      await who.getByRole('button', { name: 'Imported text', exact: true }).click()
    }
    await until(() => run(page).inputValue(), 'AB AB ab')
    await field('Find imported text').fill('AB')
    await field('Replace with').fill('CD')
    await edit('XY', 'XY AB ab')
    expect(await field('Find imported text').inputValue()).toBe('AB')
    expect(await field('Replace with').inputValue()).toBe('CD')
    await page.getByRole('button', { name: 'Preview next', exact: true }).click()
    const replace = page.getByRole('button', { name: 'Replace next', exact: true })
    await replace.waitFor()
    await edit('ZW', 'ZW AB ab')
    expect(await replace.count()).toBe(0)
    await page.getByRole('button', { name: 'Preview next', exact: true }).click()
    await replace.click()
    await until(() => run(page).inputValue(), 'ZW CD ab')
  } finally {
    await site.close()
  }
}, 180_000)
