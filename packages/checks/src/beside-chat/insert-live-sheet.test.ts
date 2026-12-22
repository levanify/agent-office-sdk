import { readDeck, shapesOn, valueAt } from '@office/deck'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { idIn, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D12 L01 previews a formula range before creating a live frame and rejects a stale review on a blank slide [cap:SL-34]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit deck addSlide': '2026-12-20',
        'edit deck addTable': '2026-12-20',
        'edit deck linkTo': '2026-12-20',
        'edit deck updateLinks': '2026-12-20',
        'edit spreadsheet setCells': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const model = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Operating model', in: shared }))
    const first = await boss.edit(model, [
      {
        edit: 'setCells',
        at: 'Sheet1!D4',
        values: [
          ['Input', 12],
          ['Double', '=E4*2'],
        ],
      },
    ])
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Plan', in: shared }))
    const created = await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const { page } = await site.as(boss, '/files/' + id)
    const dialog = page.getByRole('dialog', { name: 'Link to a spreadsheet' })
    const open = async () => {
      await page.getByRole('button', { name: 'Links, sources and checks' }).click({ timeout: 12000 })
      await page.getByRole('menuitem', { name: /Link to a spreadsheet/ }).click({ timeout: 6000 })
      const how = dialog.getByRole('combobox', { name: 'Link as', exact: true })
      await how.waitFor({ timeout: 6000 })
      expect(await how.locator('option').allTextContents()).toContain('Number or column chart')
      expect(await how.locator('option').allTextContents()).toContain('New live sheet')
      await how.selectOption({ label: 'New live sheet' })
      await dialog.getByLabel('Find a spreadsheet').fill('Operating model')
      await dialog.getByRole('button', { name: 'Find', exact: true }).click()
      await dialog
        .getByRole('combobox', { name: 'Spreadsheet', exact: true })
        .selectOption({ label: 'Operating model' })
    }
    const cells = dialog.getByLabel('Live sheet range')
    const preview = dialog.getByRole('button', { name: 'Preview live sheet', exact: true })
    const insert = dialog.getByRole('button', { name: 'Insert live sheet', exact: true })
    const range = 'Sheet1!D4:E5'
    const review = async (revision: number, result: string) => {
      await cells.fill(range)
      await preview.click()
      const sample = dialog.getByRole('table', { name: 'Live sheet preview' })
      await sample.waitFor({ timeout: 6000 })
      expect(await sample.innerText()).toContain(result)
      expect(await dialog.innerText()).toContain('Revision ' + revision)
      expect(await insert.isEnabled()).toBe(true)
    }
    const saved = async () => {
      const { deck } = readDeck(await given(boss, id))
      const slide = deck.slides[0]?.path ?? ''
      return shapesOn(deck.tree(slide)).map((s) => [s.kind, valueAt(deck, 'Slide 1/' + s.name)?.shown])
    }
    await open()
    await cells.fill('Sheet1!A1:XFD1048576')
    expect(await preview.isDisabled()).toBe(true)
    expect(await insert.isDisabled()).toBe(true)
    await review(numberIn(first), '24')
    await cells.fill('Sheet1!D4:D5')
    expect(await insert.isDisabled()).toBe(true)
    expect(await dialog.getByRole('table', { name: 'Live sheet preview' }).count()).toBe(0)
    await review(numberIn(first), '24')
    const later = await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!E4', values: [[27]] }])
    await insert.click()
    await page
      .getByText(/spreadsheet revision changed/i)
      .first()
      .waitFor({ timeout: 10000 })
    expect(await saved()).toEqual([])
    expect(numberIn(await boss.read(id))).toBe(numberIn(created))
    await open()
    await review(numberIn(later), '54')
    await insert.click()
    await until(
      saved,
      [
        [
          'table',
          [
            ['Input', '27'],
            ['Double', '54'],
          ],
        ],
      ],
      12,
    )
    await page.getByRole('button', { name: 'Edit live sheet', exact: true }).click({ timeout: 8000 })
    const frame = page.getByRole('region', { name: 'Live spreadsheet' })
    await frame.getByRole('grid').waitFor({ timeout: 12000 })
    expect(await frame.getByLabel('Go to a cell or a name').inputValue()).toBe('D4')
    await frame.getByRole('button', { name: 'Return to slide', exact: true }).click()
    expect(numberIn(await boss.read(id))).toBe(numberIn(created) + 1)
  } finally {
    await site.close()
  }
}, 120000)
