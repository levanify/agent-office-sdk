import { expect, it } from 'vitest'
import { given, importCopy, inOffice } from '../server/changed-in-office.ts'
import { good, idIn, joins } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('D06 D12 skips imported and live hidden slides, restores playback and permits direct editing [cap:SL-07] [cap:CMD-DECK-SET-SLIDE]', async () => {
  const announced = Object.fromEntries(['addSlide', 'setSlide'].map((name) => ['edit deck ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const team = await site.found()
    const { boss, shared } = team
    const editor = await joins(site.office, team, 'proxy', 'editor')
    const original = idIn(await boss.do('create', { type: 'deck', title: 'Show', in: shared }))
    good(
      await boss.edit(original, [
        ...['Intro', 'Aside', 'Main', 'End'].map((title) => ({
          edit: 'addSlide',
          layout: 'Title Only',
          where: 'end',
          title,
        })),
        { edit: 'setSlide', slide: 'Slide 2', hidden: true },
      ]),
    )
    const bytes = inOffice(await given(boss, original), (text, path) =>
      path.startsWith('ppt/slides/') ? text.replace(' show="0"', ' show="false"') : text,
    )
    const id = await importCopy(boss, original, 'pptx', bytes, shared)
    const { page } = await site.as(boss, '/files/' + id)
    const slide = (number: number) => page.getByRole('document', { name: 'Slide ' + number, exact: true })
    const thumbnail = (number: number) => page.locator('.ao-strip-slide').nth(number - 1)
    const hidden = (number: number) => thumbnail(number).getAttribute('data-hidden')
    await thumbnail(2).waitFor({ timeout: 8000 })
    expect(await hidden(2)).toBe('yes')
    await page.getByRole('button', { name: 'Present', exact: true }).click({ timeout: 8000 })
    await slide(1).waitFor({ timeout: 8000 })
    const go = async (key: string, number: number) => {
      await page.keyboard.press(key)
      await slide(number).waitFor({ timeout: 8000 })
      expect(await slide(number).isVisible()).toBe(true)
    }
    await go('ArrowRight', 3)
    await go('ArrowLeft', 1)
    const skip = async (number: number, value: boolean) => {
      good(await editor.edit(id, [{ edit: 'setSlide', slide: 'Slide ' + number, hidden: value }]))
      await until(() => hidden(number), value ? 'yes' : null, 12)
    }
    await skip(3, true)
    await go('ArrowRight', 4)
    await skip(3, false)
    await go('ArrowLeft', 3)
    await go('Home', 1)
    await page.keyboard.press('Escape')
    await slide(1).waitFor({ state: 'hidden', timeout: 8000 })
    await thumbnail(2).click()
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click({ timeout: 8000 })
    const toggle = page.getByLabel('Leave out when presenting', { exact: true })
    expect(await toggle.isChecked()).toBe(true)
    await toggle.uncheck()
    await until(() => hidden(2), null, 12)
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(() => hidden(2), 'yes', 12)
    await page
      .getByRole('button', { name: /^Redo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(() => hidden(2), null, 12)
    await page.reload()
    await thumbnail(2).waitFor({ timeout: 8000 })
    expect(await hidden(2)).toBeNull()
  } finally {
    await site.close()
  }
}, 120000)
