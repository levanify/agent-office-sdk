import { expect, it } from 'vitest'
import { sent } from '../server/changed-in-office.ts'
import { ordinaryPdf } from '../server/ordinary-pdf.cases.ts'
import { company, idIn, joins } from '../server/test-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

it('L09 lets a person mark, rewrite, add and draw on an ordinary PDF while a reader watches, and undo it all [cap:PD-01] [cap:PD-29] [cap:PD-32]', async () => {
  const site = await Site.open({ pdfPages: true })
  try {
    const team = await company(site.office, 'hands')
    const from = await sent(
      team.boss,
      'Invoice.pdf',
      await ordinaryPdf([['Invoice for Harbour Cafe', 'Total due: 100 euro'], ['Terms']]),
    )
    const id = idIn(await team.boss.do('create', { type: 'pdf', title: 'Invoice', in: team.shared, from }))
    const { page, problems } = await site.as(team.boss, '/files/' + id)
    const reader = await joins(site.office, team, 'reader', 'viewer')
    const { page: watching } = await site.as(reader, '/files/' + id)
    const button = (name: string | RegExp) => page.getByRole('button', { name, exact: true })
    const shown = (who: typeof page) =>
      who.getByRole('img', { name: 'PDF page 1 of 2', exact: true }).getAttribute('src')
    const original = await shown(watching)
    const seen = () =>
      page
        .getByRole('button', { name: /^Edit text: / })
        .evaluateAll((lines) => lines.map((line) => line.getAttribute('aria-label')))
    const changes = async (go: () => Promise<unknown>) => {
      const before = await shown(watching)
      await go()
      await until(async () => (await shown(watching)) === before, false)
      await saved(page)
    }
    const sheet = page.locator('.pdf-sheet').first()
    const at = async (x: number, y: number) => {
      const box = await sheet.boundingBox()
      if (box === null) throw Error('The page is not on the screen')
      return { x: box.x + (box.width * x) / 600, y: box.y + (box.height * y) / 800 }
    }
    const drag = async (points: readonly (readonly [number, number])[]) => {
      for (const [i, [x, y]] of points.entries()) {
        const point = await at(x, y)
        await page.mouse.move(point.x, point.y, { steps: 4 })
        if (i === 0) await page.mouse.down()
      }
      await page.mouse.up()
    }

    await page.locator('.pdf-letters').first().waitFor()
    const word = await at(80, 69)
    await page.mouse.dblclick(word.x, word.y)
    await page.keyboard.press('ControlOrMeta+c')
    await until(() => page.evaluate(() => navigator.clipboard.readText()), 'Invoice')
    await changes(() =>
      page
        .locator('.pdf-card')
        .getByRole('button', { name: /^Highlight/ })
        .click(),
    )

    await button('Edit text and pictures').click()
    await button('Edit text: Total due: 100 euro').click()
    await page.getByRole('textbox', { name: 'Text on the page' }).fill('Total due: 250 euro')
    await changes(() => button('Done').click())
    await until(seen, ['Edit text: Invoice for Harbour Cafe', 'Edit text: Total due: 250 euro'])

    await button('Add text').click()
    const empty = await at(80, 300)
    await page.mouse.click(empty.x, empty.y)
    await page.getByRole('textbox', { name: 'New text' }).fill('Paid by hand')
    await changes(() => button('Done').click())

    const buffer = await button('Draw').screenshot()
    await changes(() =>
      page.getByLabel('Add picture', { exact: true }).setInputFiles({
        name: 'square.png',
        mimeType: 'image/png',
        buffer,
      }),
    )
    await button('Turn clockwise').waitFor()
    await changes(() => button('Delete picture').click())

    await button('Draw').click()
    await drag([
      [100, 380],
      [200, 420],
      [300, 380],
    ])
    await changes(() => button('Save drawing').click())

    expect(await watching.getByRole('button', { name: /^(Edit text and pictures|Add text|Draw|Undo)$/ }).count()).toBe(
      0,
    )
    for (let left = 6; left > 0; left--) await changes(() => button('Undo').click())
    expect(await shown(watching)).toBe(original)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 240_000)

it('L09 lets a person rewrite a whole paragraph and drag it to a new width [cap:PD-01]', async () => {
  const story =
    'The harbour opens at six in the morning and closes when the last boat has come in, so please plan the delivery of fresh fish around those hours.'
  const site = await Site.open({ pdfPages: true })
  try {
    const team = await company(site.office, 'paragraph')
    const from = await sent(team.boss, 'Story.pdf', await ordinaryPdf([[story]]))
    const id = idIn(await team.boss.do('create', { type: 'pdf', title: 'Story', in: team.shared, from }))
    const { page, problems } = await site.as(team.boss, '/files/' + id)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const field = page.getByRole('textbox', { name: 'Text on the page' })
    await button('Edit text and pictures').click()
    await button('Edit text: ' + story).click()
    const next = story.replace('fresh fish', 'fresh fish and oysters')
    await field.fill(next)
    await button('Done').click()
    await button('Edit text: ' + next).click()
    const before = await field.boundingBox()
    const grip = await button('Text width').boundingBox()
    if (before === null || grip === null) throw Error('The paragraph is not on the screen')
    await page.mouse.move(grip.x + 4, grip.y + 10)
    await page.mouse.down()
    await page.mouse.move(grip.x - before.width / 3, grip.y + 10, { steps: 5 })
    await page.mouse.up()
    await button('Done').click()
    const line = button('Edit text: ' + next)
    await until(async () => ((await line.boundingBox())?.height ?? 0) > before.height, true)
    expect((await line.boundingBox())?.width).toBeLessThan(before.width * 0.75)
    await button('Undo').click()
    await until(async () => ((await line.boundingBox())?.width ?? 0) > before.width * 0.9, true)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 240_000)
