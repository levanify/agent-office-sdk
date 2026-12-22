import { readDeck, valueAt } from '@office/deck'
import { expect, it } from 'vitest'
import { given, sheetWith } from '../server/changed-in-office.ts'
import { idIn, numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('L04 applies successive approved spreadsheet changes only until automatic updates are paused [cap:SL-33]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setCells': '2026-12-20',
        'edit deck addSlide': '2026-12-20',
        'edit deck addTable': '2026-12-20',
        'edit deck updateLinks': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const model = await sheetWith(boss, 'Rates', [['Rate', 10]], shared)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Rates report', in: shared }))
    await boss.edit(id, [{ edit: 'addSlide', where: 'end', layout: 'Blank' }])
    const base = numberIn(
      await boss.edit(id, [
        {
          edit: 'addTable',
          name: 'Rates',
          slide: 'Slide 1',
          position: { x: 100, y: 50, width: 680, height: 410 },
          source: { artifact: model, range: 'Sheet1!A1:B1' },
        },
      ]),
    )
    const { page } = await site.as(boss, '/files/' + id)
    await page.locator('.ao-slide-scroll').click({ timeout: 10000 })
    await page.getByRole('button', { name: 'Edit live sheet', exact: true }).click({ timeout: 8000 })
    const frame = page.getByRole('region', { name: 'Live spreadsheet' })
    await frame.getByRole('grid').waitFor({ timeout: 12000 })
    await frame.getByRole('button', { name: 'Auto-update while open', exact: true }).click({ timeout: 8000 })
    const pause = frame.getByRole('button', { name: 'Pause automatic updates', exact: true })
    await pause.waitFor({ timeout: 5000 })
    const change = async (n: number) =>
      numberIn(await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[n]] }]))
    const saved = async () => valueAt(readDeck(await given(boss, id)).deck, 'Slide 1/Rates/B1')?.shown[0]?.[0]
    for (const n of [11, 12]) {
      const revision = await change(n)
      await frame.getByText('Checked spreadsheet revision ' + revision, { exact: true }).waitFor({ timeout: 12000 })
      expect(await saved()).toBe(String(n))
      expect(numberIn(await boss.read(id))).toBe(base + n - 10)
    }
    await pause.click()
    await frame.getByText(/Automatic updates paused/).waitFor({ timeout: 5000 })
    const final = await change(13)
    await frame.getByText('Revision ' + final, { exact: true }).waitFor({ timeout: 12000 })
    await frame.getByRole('button', { name: 'Return to slide', exact: true }).click()
    expect(await saved()).toBe('12')
    expect(numberIn(await boss.read(id))).toBe(base + 2)
    expect(numberIn(await boss.read(model))).toBe(final)
  } finally {
    await site.close()
  }
}, 120000)
