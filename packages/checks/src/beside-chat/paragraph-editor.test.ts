import { child, childrenOf, everyElement, readXml, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { slideText } from '../decks/known-decks.ts'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('D07 changes a hanging indent and line spacing, moves the current list item, undoes and reopens [cap:SL-11] [cap:SL-12] [cap:CMD-DECK-SET-PARAGRAPH-STYLE] [cap:CMD-DECK-MOVE-PARAGRAPHS]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'setParagraphStyle', 'moveParagraphs'].map((name) => ['edit deck ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'List items', in: shared }))
    const at = 'Slide 1/Content Placeholder 2'
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'Topics', texts: ['One\nTwo\nThree'] },
      {
        edit: 'setParagraphStyle',
        at,
        style: { bullet: { numbers: '1.' }, indent: 30, hanging: 18, spaceAfter: 2, lineSpacing: { points: 24 } },
      },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const amount = (name: string) => page.getByRole('textbox', { name: new RegExp('^' + name) })
    const snapshot = async () => {
      const slide = readXml(slideText(await given(boss, id), 1))
      const body = [...everyElement(slide)].find((e) => e.name === 'p:txBody' && textOf(e).includes('Three'))
      return childrenOf(body, 'a:p').map((p) => {
        const style = child(p, 'a:pPr')
        return [
          textOf(p),
          style?.attributes['indent'],
          child(child(style, 'a:lnSpc'), 'a:spcPts')?.attributes['val'],
          child(child(style, 'a:spcAft'), 'a:spcPts')?.attributes['val'],
          child(style, 'a:buAutoNum')?.attributes['type'],
        ]
      })
    }
    await page.getByRole('textbox', { name: 'Slide 1' }).focus()
    for (const key of ['Tab', 'Tab', 'F2']) await page.keyboard.press(key)
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click()
    const up = button('Move paragraphs up'),
      down = button('Move paragraphs down')
    await up.waitFor({ timeout: 8000 })
    expect(await down.isDisabled()).toBe(true)
    expect(await amount('Paragraph indent').inputValue()).toBe('30')
    const change = async (name: string, from: string, to: string) => {
      const input = amount(name)
      expect(await input.inputValue()).toBe(from)
      await input.fill(to)
      await input.press('Enter')
    }
    const one = ['One', '-228600', '2400', '200', 'arabicPeriod'],
      two = ['Two', ...one.slice(1)]
    const last = (indent: string, spacing: string, gap: string) => ['Three', indent, spacing, gap, 'arabicPeriod']
    await change('Hanging indent', '18', '22')
    await until(snapshot, [one, two, last('-279400', '2400', '200')], 10)
    await change('Fixed line spacing', '24', '29')
    await until(snapshot, [one, two, last('-279400', '2900', '200')], 10)
    await change('Space after', '2', '7')
    const three = last('-279400', '2900', '700')
    await until(snapshot, [one, two, three], 10)
    await up.click()
    await until(snapshot, [one, three, two], 10)
    expect(await down.isEnabled()).toBe(true)
    await up.click()
    await until(snapshot, [three, one, two], 10)
    expect(await up.isDisabled()).toBe(true)
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click()
    await until(snapshot, [one, three, two], 10)
    await page
      .getByRole('button', { name: /^Redo \(/ })
      .first()
      .click()
    await until(snapshot, [three, one, two], 10)
    await page.reload()
    expect(await page.getByRole('list', { name: 'On this slide' }).textContent()).toMatch(/Three[^]*One[^]*Two/)
    expect(await snapshot()).toEqual([three, one, two])
  } finally {
    await site.close()
  }
}, 120000)
