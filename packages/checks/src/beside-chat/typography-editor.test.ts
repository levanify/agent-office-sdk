import { child, childrenOf, everyElement, textOf, readXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { slideText } from '../decks/known-decks.ts'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('D07 underlines and replaces a selected two-style title in the editor and reopens the saved slide [cap:SL-10] [cap:CMD-DECK-SET-TEXT] [cap:CMD-DECK-SET-TEXT-STYLE]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'setText', 'setTextStyle', 'setParagraphStyle'].map((name) => ['edit deck ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Styled words', in: shared }))
    const at = 'Slide 1/Title 1'
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Q1 East' },
      { edit: 'setTextStyle', at, part: { find: 'Q1' }, style: { bold: true } },
      { edit: 'setTextStyle', at, part: { find: ' East' }, style: { italic: true } },
      { edit: 'setParagraphStyle', at, style: { align: 'right' } },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const runs = async () => {
      const slide = readXml(slideText(await given(boss, id), 1))
      const title = [...everyElement(slide)].find((e) => e.name === 'a:p')
      const alignment = child(title, 'a:pPr')?.attributes['algn']
      return childrenOf(title, 'a:r').map((r) => {
        const style = child(r, 'a:rPr')?.attributes
        return [textOf(child(r, 'a:t')), style?.['b'] === '1', style?.['i'] === '1', style?.['u'] === 'sng', alignment]
      })
    }
    const before = [
      ['Q1', true, false, true, 'r'],
      [' East', false, true, true, 'r'],
    ]
    const after = [
      ['FY25', true, false, true, 'r'],
      [' Europe', false, true, true, 'r'],
    ]
    const slide = page.getByRole('textbox', { name: 'Slide 1' })
    await slide.focus()
    await page.keyboard.press('Tab')
    await page.keyboard.press('Enter')
    await page.keyboard.press('ControlOrMeta+u')
    await until(runs, before, 10)
    await page.keyboard.press('ControlOrMeta+a')
    await page.keyboard.insertText('FY25 Europe')
    await until(runs, after, 10)
    await page.keyboard.press('Escape')
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click()
    await until(runs, before, 10)
    await page
      .getByRole('button', { name: /^Redo \(/ })
      .first()
      .click()
    await until(runs, after, 10)
    await page.reload()
    await page.getByRole('textbox', { name: /^(Slide 1|Title 1)$/ }).waitFor({ timeout: 10000 })
    expect(await page.getByRole('list', { name: 'On this slide' }).textContent()).toContain('FY25 Europe')
    expect(await runs()).toEqual(after)
  } finally {
    await site.close()
  }
}, 120000)
