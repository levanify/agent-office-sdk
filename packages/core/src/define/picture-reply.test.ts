import { Result } from 'effect'
import { expect, it } from 'vitest'
import { readAs } from './read-as.ts'
import { inspectedObjects } from './content-fields.ts'
it('T13 accepts anchored picture geometry and rejects nonpositive sizes while accepting later wraps [cap:DO-37]', () => {
  const picture = {
    paragraph: 'k_host',
    width: 80,
    height: 60,
    rotation: 0,
    wrap: 'inline',
    crop: { top: 0, left: 0, right: 0, bottom: 0 },
  }
  const valid = (change: Readonly<Record<string, unknown>>) =>
    Result.isSuccess(
      readAs(inspectedObjects, [
        {
          kind: 'picture',
          id: 'k_host/d1',
          place: 'picture 1',
          text: 'Plot',
          documentPicture: { ...picture, ...change },
        },
      ]),
    )
  expect(valid({})).toBe(true)
  expect(valid({ wrap: 'overlap' })).toBe(true)
  for (const change of [{ width: 0 }, { height: -1 }, { wrap: 5 }, { paragraph: '' }]) expect(valid(change)).toBe(false)
})
