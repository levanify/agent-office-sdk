import { isRefusal } from '@office/core'
import { readDeck } from '@office/deck'
import { readPlacement } from '@office/draw'
import { at, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, TryDeck } from './try-deck.ts'

it('D08 fits the complete slide or fills the portrait page, then restores the original anchors [cap:SL-02] [cap:CMD-DECK-SET-SLIDE-SIZE]', () => {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    { edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: { x: 90, y: 60, width: 180, height: 120 } },
  )
  expect(file.deck.size).toEqual({ width: 960, height: 540 })
  for (const resizePolicy of ['fit', 'crop']) {
    const done = file.tries({ edit: 'setSlideSize', width: 480, height: 720, orientation: 'portrait', resizePolicy })
    expect(done).not.toHaveProperty('refused')
    if (isRefusal(done)) throw new Error(done.message)
    const bytes = asFile(file.deck)
    const made = readDeck(bytes).deck
    expect(made.size).toEqual({ width: 480, height: 720 })
    expect(at(OfficePackage.open(bytes).xml('ppt/presentation.xml'), 'p:sldSz')?.attributes).toMatchObject({
      cx: '6096000',
      cy: '9144000',
    })
    const box = at(made.tree(made.slides[0]?.path ?? ''), 'p:cSld', 'p:spTree', 'p:sp', 'p:spPr', 'a:xfrm')
    expect(readPlacement(box)).toMatchObject(
      resizePolicy === 'fit' ? { x: 45, y: 255, width: 90, height: 60 } : { x: -280, y: 80, width: 240, height: 160 },
    )
    file.shared.takeBack(done)
    expect(file.deck.size).toEqual({ width: 960, height: 540 })
    expect(readPlacement(at(file.shapes(1)[0]?.element, 'p:spPr', 'a:xfrm'))).toMatchObject({
      x: 90,
      y: 60,
      width: 180,
      height: 120,
    })
  }
})
