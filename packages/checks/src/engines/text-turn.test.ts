import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

const author = {
  context: () => ({
    now: '2026-12-23T09:00:00.000Z',
    author: 'local',
    ids: { next: () => 'local' },
    linked: () => undefined,
    upload: () => undefined,
  }),
}

it('S07 accepts every angle that Excel can hold and refuses the ones between 180 and stacked letters [cap:SH-13]', () => {
  const book = workbooks.create('Angles', author),
    turned = (turn: number) => book.edit([{ edit: 'setStyle', range: 'Sheet1!A1', alignment: { turn } }])
  for (const turn of [0, 1, 90, 91, 180, 255]) expect(turned(turn)).not.toHaveProperty('refused')
  const before = book.revision
  for (const turn of [-1, 181, 200, 254, 256]) expect(turned(turn)).toHaveProperty('refused', 'invalid')
  expect(book.revision).toBe(before)
  book.dispose()
})
