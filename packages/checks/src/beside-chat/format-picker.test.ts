import { at, everyElement, readXml, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { slideText } from '../decks/known-decks.ts'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('D08 picks a source, transfers only the selected styles and reopens the saved result [cap:SL-13] [cap:CMD-DECK-COPY-FORMAT]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'addShape', 'copyFormat', 'setShapeStyle'].map((name) => ['edit deck ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Format copy', in: shared }))
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        name: 'Sample',
        text: 'Sample',
        kind: 'ellipse',
        position: { x: 40, y: 30, width: 200, height: 90 },
        look: { fill: '#663399', line: { colour: '#AA2255', width: 4 } },
      },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        name: 'Target',
        text: 'Keep this',
        kind: 'rect',
        position: { x: 40, y: 160, width: 200, height: 90 },
        look: { fill: '#FFEEAA', line: { colour: '#AA2255', width: 1 } },
      },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const snapshot = async () => {
      const slide = readXml(slideText(await given(boss, id), 1))
      return [...everyElement(slide)]
        .filter((e) => e.name === 'p:sp')
        .map((s) => [
          textOf(s),
          at(s, 'p:spPr', 'a:solidFill', 'a:srgbClr')?.attributes['val'],
          at(s, 'p:spPr', 'a:ln')?.attributes['w'],
        ])
    }
    const sample = ['Sample', '663399', '50800'],
      before = ['Keep this', 'FFEEAA', '12700'],
      after = ['Keep this', 'FFEEAA', '50800']
    expect(await snapshot()).toEqual([sample, before])
    await page.getByRole('textbox', { name: 'Slide 1' }).focus()
    for (const key of ['Tab', 'Tab']) await page.keyboard.press(key)
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click()
    const button = page.getByRole('button', { name: 'Copy formatting', exact: true })
    await button.waitFor({ timeout: 8000 })
    expect(await button.isDisabled()).toBe(true)
    await page.getByRole('combobox', { name: 'Copy format from' }).selectOption({ label: 'Slide 1 / Sample (1)' })
    await page.getByRole('checkbox', { name: 'Copy fill' }).uncheck()
    expect(await button.isDisabled()).toBe(true)
    await page.getByRole('checkbox', { name: 'Copy line' }).check()
    await button.click()
    await until(snapshot, [sample, after], 10)
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click()
    await until(snapshot, [sample, before], 10)
    await page
      .getByRole('button', { name: /^Redo \(/ })
      .first()
      .click()
    await until(snapshot, [sample, after], 10)
    await boss.edit(id, [
      { edit: 'setShapeStyle', shapes: ['Slide 1/Sample'], look: { line: { colour: '#123456', width: 2 } } },
    ])
    await page.reload()
    expect(await page.getByRole('list', { name: 'On this slide' }).textContent()).toContain('Keep this')
    expect(await snapshot()).toEqual([['Sample', '663399', '25400'], after])
  } finally {
    await site.close()
  }
}, 120000)
