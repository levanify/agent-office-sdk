import { openPdf } from '@office/pdf'
import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, good, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { placedPdf } from '../server/placed-pdf.cases.ts'
import { storyPdf } from '../server/story-pdf.cases.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'
it('L09 uploads a PDF picture and resizes it with an independent live viewer, undo and reload [cap:PD-14] [cap:PD-15] [cap:CMD-PDF-INSERT-IMAGE] [cap:CMD-PDF-SET-IMAGE-BOUNDS]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit pdf insertImage': '2026-12-22',
        'edit pdf setImageBounds': '2026-12-22',
      },
    },
  })
  try {
    const team = await company(site.office, 'photos')
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Album',
        in: team.shared,
        from: await sent(team.boss, 'Album.pdf', storyPdf()),
      }),
    )
    const { page } = await site.as(team.boss, '/files/' + id)
    await openTools(page)
    const { page: viewer } = await site.as(await joins(site.office, team, 'reader', 'viewer'), '/files/' + id, {
      width: 560,
      height: 800,
    })
    await openTools(viewer)
    const button = (who: typeof page, name: string) => who.getByRole('button', { name, exact: true })
    const field = (name: string) => page.getByRole('spinbutton', { name, exact: true })
    const image = () => viewer.getByRole('img', { name: 'PDF page 1 of 2', exact: true }).getAttribute('src')
    const select = page.getByRole('combobox', { name: 'PDF image' })
    const original = await image()
    expect(await button(viewer, 'Insert image').count()).toBe(0)
    await button(page, 'Insert image').click()
    const picture = good(good(openPdf(placedPdf())).render({ page: 1 }))
      .media.values()
      .next().value?.bytes
    if (!picture) throw Error('Missing example image')
    const picker = page.getByLabel('JPEG file', { exact: true })
    await picker.setInputFiles({ name: 'broken.jpg', mimeType: 'image/jpeg', buffer: Buffer.from('incomplete') })
    await button(page, 'Place image').click()
    await page
      .getByRole('alert')
      .filter({ hasText: /baseline JPEG/i })
      .first()
      .waitFor()
    await picker.setInputFiles({ name: 'study.jpg', mimeType: 'image/jpeg', buffer: Buffer.from(picture) })
    for (const [name, value] of [
      ['Image left', '12'],
      ['Image top', '10'],
      ['Image width', '24'],
      ['Image height', '32'],
    ] as const)
      await field(name).fill(value)
    await button(page, 'Place image').click()
    await until(async () => (await image()) !== original, true)
    const inserted = await image()
    await select.selectOption({ index: 1 })
    await page.getByText('12 × 16 pixels', { exact: true }).waitFor()
    expect(await field('Image width').inputValue()).toBe('24')
    await field('Image left').fill('199')
    await button(page, 'Move or resize image').click()
    await page.getByRole('alert').filter({ hasText: /crop/i }).first().waitFor()
    await field('Image left').fill('30')
    await field('Image width').fill('36')
    await field('Image height').fill('48')
    await button(page, 'Move or resize image').click()
    await until(async () => (await image()) !== inserted, true)
    const resized = await image()
    await button(page, 'Undo').click()
    await until(image, inserted)
    await button(page, 'Redo').click()
    await until(image, resized)
    expect(await viewer.getByRole('combobox', { name: 'PDF image' }).count()).toBe(0)
    await page.reload()
    await openTools(page)
    await select.selectOption({ index: 1 })
    expect(await field('Image width').inputValue()).toBe('36')
    expect(await field('Image left').inputValue()).toBe('30')
  } finally {
    await site.close()
  }
}, 240000)
