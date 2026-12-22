import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { cropped } from './text-bounds.cases.ts'
function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
it('L09 offsets a managed story when its PDF crop moves and rejects a clipped story without changing the file [cap:PD-25] [cap:CMD-PDF-PAGE-BOXES]', () => {
  const bytes = cropped('wrapped')
  const reader = good(openPdf(bytes)),
    draft = good(reader.edit('editor', shelfContext()))
  const command = {
    edit: 'pageBoxes',
    ids: ['3 0 R'],
    media: [0, 0, 200, 100],
    crop: [14, 5, 150, 85],
    scale: 1,
  } as const
  expect(
    draft.pageBoxes({ ids: command.ids, media: command.media, crop: command.crop, scale: 2, revision: 0 }),
  ).toHaveProperty('refused', 'unsupported')
  expect(draft.editAt(0, [command, { ...command, crop: [80, 20, 150, 85] }])).toHaveProperty('refused', 'unsupported')
  expect(draft.save()).toEqual(bytes)
  expect(draft.editAt(0, [{ edit: 'rotatePages', ids: command.ids, angle: 90 }, command])).toBe(1)
  const copy = good(openPdf(good(draft.save())))
  expect(copy.textBoxes()[0]).toMatchObject({ box: { x: 8, y: 5, width: 18, height: 46 } })
  expect(good(copy.pageIndex({ media: true }))[0]).toMatchObject({
    crop: command.crop,
    media: command.media,
    angle: 90,
  })
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(bytes)
})
