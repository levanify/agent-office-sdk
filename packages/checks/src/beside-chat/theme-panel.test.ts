import { readDeck, read } from '@office/deck'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D03 previews inherited slide colors without publishing and applies a shared theme in one undo step [cap:SL-05] [cap:CMD-DECK-SET-THEME]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'setBackground', 'setTheme'].map((name) => ['edit deck ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Design', in: shared }))
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      { edit: 'setBackground', slides: ['Slide 1'], background: { theme: 'accent1' } },
      { edit: 'setBackground', slides: ['Slide 2'], background: '#778899' },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const format = page.getByRole('button', { name: /^Format \(/ }).first()
    const open = page.getByRole('button', { name: 'Edit theme', exact: true })
    const apply = page.getByRole('button', { name: 'Apply theme', exact: true })
    const hex = page.getByLabel('Theme hex color', { exact: true })
    const heading = page.getByLabel('Heading font', { exact: true })
    const current = async () => {
      const deck = readDeck(await given(boss, id)).deck
      return ['Theme of Slide 1', 'Background of Slide 1', 'Background of Slide 2']
        .map((place) => {
          const result = read(deck, { what: 'object', place, role: 'editor', limit: 1, after: undefined })
          if ('refused' in result) throw Error(result.message)
          return result.objects?.[0]?.text
        })
        .join(' ')
    }
    const pixel = async (slide: string) =>
      page.getByLabel('Theme preview for ' + slide, { exact: true }).evaluate((node) => {
        if (!(node instanceof HTMLCanvasElement)) throw Error('Missing slide preview')
        const rgba = node.getContext('2d')?.getImageData(5, 5, 1, 1).data
        return Array.from(rgba ?? [])
      })
    await format.click({ timeout: 8000 })
    await open.click({ timeout: 8000 })
    expect(await page.getByLabel('Affected slides').textContent()).toContain('2 slides')
    expect(await pixel('Slide 1')).toEqual([31, 78, 121, 255])
    const before = await current()
    await hex.fill('invalid')
    expect(await apply.isDisabled()).toBe(true)
    await hex.fill('#135724')
    await heading.fill('Georgia')
    expect(await pixel('Slide 1')).toEqual([19, 87, 36, 255])
    await page.getByRole('combobox', { name: 'Preview slide', exact: true }).selectOption('Slide 2', { timeout: 8000 })
    expect(await pixel('Slide 2')).toEqual([119, 136, 153, 255])
    expect(await current()).toBe(before)
    await apply.click()
    await until(async () => (await current()).includes('Georgia'), true, 12)
    const after = await current()
    expect(after).toContain('#135724')
    expect(after).toContain('#778899')
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(current, before, 12)
    await page
      .getByRole('button', { name: /^Redo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(current, after, 12)
    await page.reload()
    await format.click({ timeout: 8000 })
    await open.click({ timeout: 8000 })
    expect(await heading.inputValue()).toBe('Georgia')
    expect(await hex.inputValue()).toBe('#135724')
  } finally {
    await site.close()
  }
}, 120000)
