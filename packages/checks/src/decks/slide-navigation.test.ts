import { isRefusal } from '@office/core'
import { read, type DeckReader } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { filled, asFile, reopened } from './try-deck.ts'

const at = 'Slide 1/Title 1'
const click = { edit: 'setNavigation', at, trigger: 'click' }
const hover = { ...click, trigger: 'hover' }
const show = { sequence: ['Slide 3', 'Slide 2'] }
const jump = { slide: 'Slide 2' }
function readTitle(deck: DeckReader, place = at) {
  const result = read(deck, { what: 'content', place, role: 'editor', after: undefined, limit: 100 })
  if (isRefusal(result)) throw new Error(result.message)
  return result.text?.[0]
}

it('D07 D06 assigns click and hover actions separately, clears one, and restores the hidden target on undo [cap:SL-37]', () => {
  const file = filled()
  file.does(
    { edit: 'setSlide', slide: 'Slide 2', hidden: true },
    { edit: 'setHyperlink', at, part: { find: 'grew' }, to: 'Slide 3' },
  )
  const added = file.tries(
    { ...click, action: jump },
    { ...hover, action: show },
    { ...click, at: 'Slide 2/Title 1', action: { return: true } },
  )
  expect(isRefusal(added)).toBe(false)
  const both = { click: jump, hover: show }
  expect(readTitle(file.deck)).toMatchObject({ navigation: both })
  const clear = file.does({ ...click, action: null })
  expect(readTitle(file.deck)).toMatchObject({
    navigation: { hover: show },
    hyperlinks: [{ to: 'Slide 3', part: { from: 8, to: 12 } }],
  })
  expect(readTitle(file.deck)).not.toHaveProperty('navigation.click')
  file.shared.takeBack(clear)
  expect(readTitle(file.deck)).toMatchObject({ navigation: both })
  file.shared.replay(clear)
  expect(readTitle(file.deck)).not.toHaveProperty('navigation.click')
})

it('D07 D06 keeps a native custom show and return action through slide reorder and file reopening [cap:SL-37]', () => {
  const file = filled()
  const saved = file.tries(
    { ...click, action: show },
    { ...hover, action: jump },
    { ...click, at: 'Slide 2/Title 1', action: { return: true } },
  )
  expect(isRefusal(saved)).toBe(false)
  file.does({ edit: 'moveSlides', slides: ['Slide 2'], where: 'end' })
  const bytes = asFile(file.deck),
    pack = OfficePackage.open(bytes)
  const [first, , last] = file.deck.slides
  if (first === undefined || last === undefined) throw new Error('Missing slides')
  expect(pack.text(first.path)).toContain('ppaction://customshow?id=')
  expect(pack.text(first.path)).toContain('a:hlinkHover')
  expect(pack.text(first.path)).toContain('ppaction://hlinksldjump')
  expect(pack.text(last.path)).toContain('ppaction://hlinkshowjump?jump=lastslideviewed')
  expect(pack.text(file.deck.main)).toContain('p:custShowLst')
  expect(pack.relations(first.path).some((r) => r.target === last.path && !r.external)).toBe(true)
  const copy = reopened(file.deck)
  expect(readTitle(copy)).toMatchObject({
    navigation: { click: { sequence: ['Slide 2', 'Slide 3'] }, hover: { slide: 'Slide 3' } },
  })
  expect(readTitle(copy, 'Slide 3/Title 1')).toMatchObject({ navigation: { click: { return: true } } })
})

it('D07 D06 refuses missing destinations and external hover actions without changing an existing sequence [cap:SL-37]', () => {
  const file = filled()
  expect(isRefusal(file.tries({ ...click, action: show }))).toBe(false)
  const before = file.save()
  for (const action of [
    { slide: 'Slide 2/Title 1' },
    { slide: 'Slide 99' },
    { sequence: ['Slide 3', 'Slide 98'] },
    { sequence: [] },
    { slide: 'https://example.invalid/' },
    { return: false },
  ]) {
    expect(file.tries({ ...hover, action })).toMatchObject({ refused: 'invalid' })
    expect(file.save()).toEqual(before)
  }
  expect(file.tries({ ...hover, action: jump, at: 'Slide 2/Table 2/A1' })).toMatchObject({ refused: 'invalid' })
  expect(file.save()).toEqual(before)
})
