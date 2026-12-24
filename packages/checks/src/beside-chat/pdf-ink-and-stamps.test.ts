import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { company, idIn, joins } from '../server/test-office.ts'
import { sent } from '../server/changed-in-office.ts'
import { selectablePdf } from '../server/selectable-pdf.cases.ts'
import { openTools, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 draws ink, revises a pen and places a dated PDF stamp with an independent viewer [cap:PD-32] [cap:PD-33] [cap:CMD-PDF-INK] [cap:CMD-PDF-STAMP]', async () => {
  const current = await ownList()
  const site = await Site.open({
    pdfPages: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit pdf ink': '2026-12-22',
        'edit pdf stamp': '2026-12-22',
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
    const image = (who: typeof page) =>
      who.getByRole('img', { name: 'PDF page 1 of 2', exact: true }).getAttribute('src')
    const remote = () => image(viewer)
    const original = await remote()
    const tools = () => button('Drawings and stamps').click()
    const field = (name: string) => page.getByRole('spinbutton', { name, exact: true })
    const penWidth = () => page.getByRole('combobox', { name: 'Pen width', exact: true })
    await button('Draw').click()
    const canvas = page.getByRole('img', { name: 'Draw on PDF page 1' })
    await canvas.scrollIntoViewIfNeeded()
    const bounds = await canvas.boundingBox()
    if (bounds === null) throw Error('Missing drawing page')
    const move = (x: number, y: number) =>
      page.mouse.move(bounds.x + bounds.width * x, bounds.y + bounds.height * y, { steps: 4 })
    await move(0.15, 0.3)
    await page.mouse.down()
    await move(0.35, 0.45)
    await move(0.75, 0.2)
    await page.mouse.up()
    await button('Save drawing').click()
    await until(async () => (await remote()) !== original, true)
    const ink = await remote()
    await until(() => image(page), ink)
    await tools()
    await button('Edit ink a_1').click()
    await penWidth().selectOption('8')
    await button('Save drawing').click()
    await until(async () => (await remote()) !== ink, true)
    const wider = await remote()
    await until(() => image(page), wider)
    await button('Add stamp').click()
    await page.getByLabel('Stamp template').selectOption('PAID')
    await page.getByLabel('Stamp date').fill('2024-02-29')
    await field('Stamp Y').fill('100')
    await button('Save stamp').click()
    await until(async () => (await remote()) !== wider, true)
    const stamped = await remote()
    await until(() => image(page), stamped)
    await viewer.getByRole('button', { name: 'Drawings and stamps' }).click()
    await viewer.getByText('PAID 2024-02-29 · Visual stamp only', { exact: true }).waitFor()
    expect(
      await viewer.getByRole('button', { name: /^(Draw|Add stamp|Edit ink.*|Edit stamp.*|Remove .*)$/ }).count(),
    ).toBe(0)
    await button('Undo').click()
    await until(remote, wider)
    await button('Redo').click()
    await until(remote, stamped)
    await page.reload()
    await openTools(page)
    await until(() => image(page), stamped)
    await tools()
    await button('Edit ink a_1').click()
    expect(await penWidth().inputValue()).toBe('8')
    await button('Edit stamp a_2').click()
    expect(await field('Stamp Y').inputValue()).toBe('100')
    expect(await page.getByLabel('Stamp date').inputValue()).toBe('2024-02-29')
    await viewer.getByRole('button', { name: 'Layers', exact: true }).click()
    await viewer.getByRole('checkbox', { name: 'Print preview', exact: true }).check()
    await until(remote, stamped)
    expect(stamped).not.toBe(original)
  } finally {
    await site.close()
  }
}, 240000)
