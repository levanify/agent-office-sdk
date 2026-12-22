import { expect, it } from 'vitest'
import { at, child, childrenOf, OfficePackage } from '@office/ooxml'
import { asFile, filled } from '../decks/try-deck.ts'

it('D10 preserves explicit full-image placement after a matching upload replaces an uncropped logo [cap:SL-19] [cap:CMD-DECK-REPLACE-PICTURE]', () => {
  const file = filled()
  function source() {
    const pack = OfficePackage.open(asFile(file.deck))
    const path = file.deck.slides[1]?.path
    const shapes = at(pack.xml(path ?? ''), 'p:cSld', 'p:spTree')
    const picture = childrenOf(shapes, 'p:pic')[0]
    const fill = child(picture, 'p:blipFill')
    expect(child(fill, 'a:blip')).toBeDefined()
    return child(fill, 'a:srcRect')
  }
  const before = file.save()
  expect(source()).toBeUndefined()
  const change = file.does({ edit: 'replacePicture', picture: 'Slide 2/Picture 3', upload: 'u_other' })
  expect(source()?.attributes).toEqual({})
  const saved = file.save()
  file.shared.takeBack(change)
  expect(file.save()).toEqual(before)
  file.shared.replay(change)
  expect(file.save()).toEqual(saved)
  expect(source()?.attributes).toEqual({})
})
