import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { cropTrial } from '../server/crop-trial.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 crops and stacks PDF pictures beside a live reader then clears a saved crop after reload [cap:PD-17] [cap:PD-18] [cap:CMD-PDF-IMAGE-CROP] [cap:CMD-PDF-IMAGE-ORDER]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: { ...current.announced, 'edit pdf imageCrop': '2026-12-22', 'edit pdf imageOrder': '2026-12-22' },
    },
  })
  try {
    const team = await company(site.office, 'pictures')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Prints',
        in: team.shared,
        from: await sent(team.boss, 'Prints.pdf', cropTrial()),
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
    const field = (name: string) => page.getByRole('spinbutton', { name: 'Crop ' + name, exact: true })
    const picture = (who: typeof page) =>
      who.getByRole('img', { name: 'PDF page 1 of 2', exact: true }).getAttribute('src')
    const image = () => picture(viewer)
    const select = page.getByRole('combobox', { name: 'PDF image' })
    const original = await image()
    expect(await viewer.getByRole('button', { name: /Apply crop|Send to back/ }).count()).toBe(0)
    await select.selectOption('i_C')
    await page.getByText(/full image.*recover/i).waitFor()
    expect(await field('width').inputValue()).toBe('12')
    await field('left').fill('3')
    await button('Apply crop').click()
    await page
      .getByRole('alert')
      .filter({ hasText: /pixels/ })
      .first()
      .waitFor()
    await field('width').fill('6')
    await field('height').fill('12')
    await button('Apply crop').click()
    await until(async () => (await image()) !== original, true)
    const cropped = await image()
    await until(() => picture(page), cropped)
    await select.selectOption('i_C')
    await button('Send to back').click()
    await until(async () => (await image()) !== cropped, true)
    const behind = await image()
    await button('Undo').click()
    await until(image, cropped)
    await button('Redo').click()
    await until(image, behind)
    await page.reload()
    await openTools(page)
    await select.selectOption({ index: 1 })
    expect(await select.inputValue()).toBe('i_C')
    expect(await field('width').inputValue()).toBe('6')
    await button('Bring to front').click()
    for (const who of [viewer, page]) await until(() => picture(who), cropped)
    await select.selectOption('i_C')
    await button('Clear crop').click()
    await until(image, original)
  } finally {
    await site.close()
  }
}, 240000)
