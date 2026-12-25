import { placeFrom } from '@office/core'
import { expect, it } from 'vitest'
import { KeptMarks } from './kept-marks.ts'

it('M07 makes the mark of a place once, until the file changes', () => {
  let made = 0,
    revision = 1
  const kept = new KeptMarks(() => (place) => {
      made++
      return place === 'gone' ? undefined : `${place}@${revision}`
    }),
    [here, gone] = [placeFrom('here'), placeFrom('gone')]
  expect([kept.now()(here), kept.now()(here), kept.now()(gone), kept.now()(gone), made]).toEqual([
    'here@1',
    'here@1',
    undefined,
    undefined,
    2,
  ])
  kept.change(() => {
    revision = 2
  })
  expect([kept.now()(here), made]).toEqual(['here@2', 3])
})
