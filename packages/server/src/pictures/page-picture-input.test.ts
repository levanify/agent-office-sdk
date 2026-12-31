import { readFile } from 'node:fs/promises'
import * as canvas from '@napi-rs/canvas'
import { loadFonts, pagePicture, type Pages } from '@office/draw'
import { expect, it } from 'vitest'

const drawn = async () => ({
  canvas,
  fonts: await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url))),
  TextDecoder,
})
const white = (): Pages => ({
  count: 2,
  page: (index) =>
    index === 0 || index === 1 ? { title: 'Pier', width: 100, height: 50, instructions: [], notExact: [] } : undefined,
  media: () => undefined,
})

it('T14 refuses a page number that is not a whole number from zero, and says how to count [cap:SL-64]', async () => {
  const its = await drawn()
  for (const index of [-1, 0.5, Number.NaN])
    expect(await pagePicture(white(), index, its)).toMatchObject({
      refused: 'invalid',
      message: 'Give the page as a whole number. The first page is 0',
    })
})
it('T14 refuses a format that it cannot write instead of returning a PNG [cap:SL-64]', async () => {
  const answer: unknown = await Reflect.apply(pagePicture, undefined, [
    white(),
    0,
    { ...(await drawn()), format: 'webp' },
  ])
  expect(answer).toMatchObject({ refused: 'invalid', message: 'The format is png or jpeg' })
})
