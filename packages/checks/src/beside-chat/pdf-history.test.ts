import { ownList } from '@office/server'
import { it, expect } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { storyPdf } from '../server/story-pdf.cases.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 keeps the author on the next PDF page during undo and redo while a reader watches the edited page [cap:PD-13]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: { ...current, announced: { ...current.announced, 'edit pdf setTextBox': '2026-12-22' } },
  })
  try {
    const team = await company(site.office, 'history')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'History',
        in: team.shared,
        from: await sent(team.boss, 'History.pdf', storyPdf()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id)
    await openTools(page)
    const { page: reader } = await site.as(await joins(site.office, team, 'observe', 'viewer'), '/files/' + id, {
      width: 560,
      height: 800,
    })
    await openTools(reader)
    const button = (who: typeof page, name: string) => who.getByRole('button', { name, exact: true })
    const text = (who: typeof page) => who.getByRole('textbox', { name: 'Story text', exact: true })
    const selected = page.getByRole('img', { name: 'PDF page 2 of 2', exact: true })
    const image = () => reader.getByRole('img', { name: 'PDF page 1 of 2', exact: true }).getAttribute('src')
    await button(page, 'Text box').click()
    await button(reader, 'Text box').click()
    await text(page).fill('Alpha')
    for (const [name, value] of [
      ['Left', '12'],
      ['Top', '10'],
      ['Width', '30'],
      ['Height', '22'],
      ['Point size', '10'],
    ] as const)
      await page.getByRole('spinbutton', { name, exact: true }).fill(value)
    const empty = await image()
    await button(page, 'Insert text').click()
    await until(() => text(reader).inputValue(), 'Alpha')
    await until(async () => (await image()) !== empty, true)
    const first = await image()
    await button(page, 'Save text').waitFor()
    await text(page).fill('Gamma')
    await button(page, 'Save text').click()
    await until(() => text(reader).inputValue(), 'Gamma')
    await until(async () => (await image()) !== first, true)
    const changed = await image()
    await button(page, 'Show page 2').click()
    const artwork = await selected.getAttribute('src')
    await button(page, 'Undo').click()
    await until(() => text(reader).inputValue(), 'Alpha')
    await until(image, first)
    expect(await selected.getAttribute('src')).toBe(artwork)
    await button(page, 'Redo').click()
    await until(() => text(reader).inputValue(), 'Gamma')
    await until(image, changed)
    expect(await selected.getAttribute('src')).toBe(artwork)
    for (const action of ['Undo', 'Redo', 'Save text']) expect(await button(reader, action).count()).toBe(0)
    await page.reload()
    await openTools(page)
    await button(page, 'Show page 1').click()
    await until(() => page.getByRole('img', { name: 'PDF page 1 of 2', exact: true }).getAttribute('src'), changed)
    await button(page, 'Text box').click()
    await until(() => text(page).inputValue(), 'Gamma')
  } finally {
    await site.close()
  }
}, 240000)
