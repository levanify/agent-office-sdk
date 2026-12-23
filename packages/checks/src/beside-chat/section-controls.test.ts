import { expect, it } from 'vitest'
import { good, idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('D06 folds and moves a heading without changing which slide is skipped [cap:SL-08] [cap:CMD-DECK-SET-SECTION]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'setSlide', 'setSection'].map((name) => ['edit deck ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Sections', in: shared }))
    good(
      await boss.edit(id, [
        ...['Intro', 'Aside', 'Result', 'End'].map((title) => ({
          edit: 'addSlide',
          layout: 'Title Only',
          title,
          where: 'end',
        })),
        { edit: 'setSlide', slide: 'Slide 1', section: 'Intro' },
        { edit: 'setSlide', slide: 'Slide 2', section: 'Review', hidden: true },
        { edit: 'setSlide', slide: 'Slide 4', section: 'End' },
      ]),
    )
    const { page } = await site.as(boss, '/files/' + id)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const click = async (name: string) => button(name).click({ timeout: 8000 })
    const thumbs = page.locator('.ao-strip-slide')
    const labels = () =>
      page
        .locator('.ao-strip-section')
        .evaluateAll((elements) => elements.map((el) => el.getAttribute('aria-label')).join('|'))
    await thumbs.first().waitFor({ timeout: 8000 })
    expect(await button('Collapse Review').count()).toBe(1)
    await click('Collapse Review')
    await until(() => thumbs.count(), 2, 12)
    expect(await labels()).toBe('Intro|Review|End')
    await click('Move Review up')
    await until(labels, 'Review|Intro|End', 12)
    await page.reload()
    await button('Expand Review').waitFor({ timeout: 8000 })
    expect(await labels()).toBe('Review|Intro|End')
    expect(await thumbs.count()).toBe(2)
    await click('Expand Review')
    await until(() => thumbs.count(), 4, 12)
    expect(await thumbs.first().getAttribute('data-hidden')).toBe('yes')
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(() => thumbs.count(), 2, 12)
    await page
      .getByRole('button', { name: /^Redo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(() => thumbs.count(), 4, 12)
    await click('Move Review down')
    await until(labels, 'Intro|Review|End', 12)
    expect(await thumbs.nth(1).getAttribute('data-hidden')).toBe('yes')
  } finally {
    await site.close()
  }
}, 120000)
