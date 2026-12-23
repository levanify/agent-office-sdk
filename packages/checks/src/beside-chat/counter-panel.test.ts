import { child, everyElement, textOf, readXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { slideText } from '../decks/known-decks.ts'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('D06 edits a slide counter in the footer panel, checks valid fields and reopens with the same format [cap:SL-09] [cap:CMD-DECK-SET-FOOTER] [cap:CMD-DECK-SET-SLIDE-NUMBERS]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'setFooter', 'setSlideNumbers'].map((name) => ['edit deck ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Counters', in: shared }))
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Title Only', title: 'First', where: 'end' },
      { edit: 'addSlide', layout: 'Title Only', title: 'Second', where: 'end' },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const label = (name: string) => page.getByLabel(name, { exact: true })
    const fields = async () => {
      const bytes = await given(boss, id)
      return [1, 2].map((i) =>
        [...everyElement(readXml(slideText(bytes, i)))]
          .filter((e) => e.name === 'a:fld' && e.attributes['type'] === 'slidenum')
          .map((e) => textOf(child(e, 'a:t')))
          .join(''),
      )
    }
    const open = () =>
      page
        .getByRole('button', { name: /^Format \(/ })
        .first()
        .click({ timeout: 8000 })
    await open()
    const format = label('Number format'),
      start = label('Start numbering at'),
      apply = page.getByRole('button', { name: 'Apply slide numbers', exact: true })
    await format.waitFor({ timeout: 8000 })
    await label('Slide number').check()
    await until(fields, ['1', ''], 12)
    await start.fill('-1')
    expect(await apply.isDisabled()).toBe(true)
    await start.fill('11')
    await format.fill('Page {n} / {n}')
    expect(await apply.isDisabled()).toBe(true)
    await format.fill('Page {n}')
    await label('Number all slides').check()
    await apply.click()
    await until(fields, ['11', '12'], 12)
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click()
    await until(fields, ['1', ''], 12)
    await page
      .getByRole('button', { name: /^Redo \(/ })
      .first()
      .click()
    await until(fields, ['11', '12'], 12)
    await page.reload()
    await open()
    expect(await start.inputValue()).toBe('11')
    expect(await format.inputValue()).toBe('Page {n}')
    await page.locator('.ao-strip-slide').nth(1).click()
    expect(await label('Slide number').isChecked()).toBe(true)
    await label('Slide number').uncheck()
    await until(fields, ['11', ''], 12)
  } finally {
    await site.close()
  }
}, 120000)
