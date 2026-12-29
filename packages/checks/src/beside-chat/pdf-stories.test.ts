import { ownList } from '@office/server'
import { it, expect } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { storyPdf } from '../server/story-pdf.cases.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'
it('L09 edits PDF story text, glyphs and wrap with a narrow live viewer, undo and reopening [cap:PD-08] [cap:PD-09] [cap:PD-10] [cap:CMD-PDF-SET-TEXT-BOX] [cap:CMD-PDF-SET-TEXT-STYLE] [cap:CMD-PDF-SET-TEXT-BOUNDS]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit pdf setTextBox': '2026-12-22',
        'edit pdf setTextStyle': '2026-12-22',
        'edit pdf setTextBounds': '2026-12-22',
      },
    },
  })
  try {
    const team = await company(site.office, 'stories')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Stories',
        in: team.shared,
        from: await sent(team.boss, 'Stories.pdf', storyPdf()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id)
    await openTools(page)
    const { page: viewer } = await site.as(await joins(site.office, team, 'observe', 'viewer'), '/files/' + id, {
      width: 560,
      height: 800,
    })
    await openTools(viewer)
    const button = (who: typeof page, name: string) => who.getByRole('button', { name, exact: true })
    const field = (name: string) => page.getByRole('spinbutton', { name, exact: true })
    const story = (who: typeof page) => who.getByRole('textbox', { name: 'Story text' })
    const image = () => viewer.getByRole('img', { name: 'PDF page 1 of 2', exact: true }).getAttribute('src')
    const initial = await image()
    await button(viewer, 'Text box').click()
    await button(page, 'Text box').click()
    await story(page).fill('Alpha\nBeta')
    for (const [name, value] of [
      ['Left', '12'],
      ['Top', '10'],
      ['Width', '30'],
      ['Height', '22'],
      ['Point size', '10'],
    ] as const)
      await field(name).fill(value)
    await button(page, 'Insert text').click()
    await until(() => story(viewer).inputValue(), 'Alpha\nBeta')
    expect(await story(viewer).isEditable()).toBe(false)
    expect(await button(viewer, 'Save text').count()).toBe(0)
    await until(async () => (await image()) !== initial, true)
    const first = await image()
    await story(page).fill('Gamma\nBeta')
    await button(page, 'Save text').click()
    await until(() => story(viewer).inputValue(), 'Gamma\nBeta')
    await until(async () => (await image()) !== first, true)
    const unstyled = await image()
    await field('Range start').fill('1')
    await field('Range end').fill('4')
    await page.getByRole('combobox', { name: 'Font weight' }).selectOption('bold')
    await page.getByRole('textbox', { name: 'Text color' }).fill('#ff0000')
    await button(page, 'Apply style').click()
    await viewer.getByText('1–4 · Courier bold · #ff0000', { exact: true }).waitFor()
    await viewer
      .getByText(/Showing Courier Bold with Liberation Mono Bold/)
      .first()
      .waitFor()
    await until(async () => (await image()) !== unstyled, true)
    const styled = await image()
    for (const [name, value] of [
      ['Left', '20'],
      ['Top', '5'],
      ['Width', '18'],
      ['Height', '46'],
    ] as const)
      await field(name).fill(value)
    await button(page, 'Move or resize').click()
    await page.getByRole('alert').filter({ hasText: /clip/i }).first().waitFor()
    await page.getByRole('combobox', { name: 'Text fit' }).selectOption('wrap')
    await button(page, 'Move or resize').click()
    await viewer.getByText('4 lines · baselines 13, 25, 37, 49 pt', { exact: true }).waitFor()
    await until(async () => (await image()) !== styled, true)
    await button(page, 'Undo').click()
    await until(() => image(), styled)
    await button(page, 'Redo').click()
    await viewer.getByText('4 lines · baselines 13, 25, 37, 49 pt', { exact: true }).waitFor()
    await page.reload()
    await openTools(page)
    await button(page, 'Text box').click()
    expect(await story(page).inputValue()).toBe('Gamma\nBeta')
    expect(await field('Width').inputValue()).toBe('18')
    await button(page, 'Show page 2').click()
    await page
      .getByText(/blank page/i)
      .first()
      .waitFor()
    expect(await button(page, 'Insert text').count()).toBe(0)
  } finally {
    await site.close()
  }
}, 240000)
