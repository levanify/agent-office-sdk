import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const announced = {
  announced: { 'edit deck addSlide': '2026-12-20', 'edit deck setSlide': '2026-12-20' },
  able: {},
}
async function twoSlides(site: Site, advanceMs?: number) {
  const { boss, shared } = await site.found(),
    id = idIn(await boss.do('create', { type: 'deck', title: 'Ending', in: shared }))
  for (let i = 0; i < 2; i++) await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
  if (advanceMs !== undefined) await boss.edit(id, [{ edit: 'setSlide', slide: 'Slide 2', advanceMs }])
  return site.as(boss, '/files/' + id)
}
const screen = (page: Page, name: string) => page.getByRole('document', { name, exact: true })
async function presented(page: Page) {
  await page.getByRole('button', { name: 'Present', exact: true }).click({ timeout: 8000 })
  await screen(page, 'Slide 1').waitFor({ timeout: 8000 })
}
async function goesBackAndLeaves(page: Page) {
  const end = screen(page, 'End of the slides')
  await end.waitFor({ timeout: 8000 })
  await page.keyboard.press('ArrowLeft')
  await screen(page, 'Slide 2').waitFor({ timeout: 3000 })
  await page.keyboard.press('ArrowRight')
  await end.waitFor({ timeout: 3000 })
  await page.keyboard.press('Escape')
  await page.locator('.ao-present').waitFor({ state: 'detached', timeout: 5000 })
  return page.getByRole('button', { name: 'Present', exact: true }).isVisible()
}
for (const [way, finish] of [
  ['a key', (page: Page) => page.keyboard.press('ArrowRight')],
  ['a click', (page: Page) => screen(page, 'Slide 2').click()],
] as const)
  it(`D12 goes back from the end of the slides and leaves with Escape after ${way} [cap:SL-46]`, async () => {
    const site = await Site.open({ announced })
    try {
      const { page } = await twoSlides(site)
      await presented(page)
      await page.keyboard.press('ArrowRight')
      await screen(page, 'Slide 2').waitFor({ timeout: 5000 })
      await finish(page)
      expect(await goesBackAndLeaves(page)).toBe(true)
    } finally {
      await site.close()
    }
  }, 90000)
it('D12 goes back from the end of the slides and leaves with Escape after a slide that advances on time [cap:SL-46] [cap:SL-50]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page } = await twoSlides(site, 1500)
    await presented(page)
    await page.keyboard.press('ArrowRight')
    expect(await goesBackAndLeaves(page)).toBe(true)
  } finally {
    await site.close()
  }
}, 90000)
it('D12 ends the show with Escape from Presenter view after its last slide and after a click beside the buttons [cap:SL-48]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, context } = await twoSlides(site)
    const panel = page.getByRole('dialog', { name: 'Presenter view', exact: true })
    const starts = async () => {
      const opened = context.waitForEvent('page', { timeout: 10000 })
      await page.getByRole('button', { name: 'Presenter view', exact: true }).click({ timeout: 8000 })
      await (await opened).getByLabel('Slide 1', { exact: true }).waitFor({ timeout: 6000 })
      await panel.waitFor({ timeout: 5000 })
      await page.bringToFront()
    }
    await starts()
    const next = panel.getByRole('button', { name: 'Next slide', exact: true })
    await next.click({ timeout: 5000 })
    await until(() => next.isDisabled(), true, 5)
    await page.keyboard.press('Escape')
    await panel.waitFor({ state: 'detached', timeout: 5000 })
    await starts()
    await panel.getByRole('heading', { name: 'Speaker notes', exact: true }).click()
    await page.keyboard.press('Escape')
    await panel.waitFor({ state: 'detached', timeout: 5000 })
    expect(await panel.count()).toBe(0)
  } finally {
    await site.close()
  }
}, 90000)
