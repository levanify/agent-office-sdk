import { readFile } from 'node:fs/promises'
import * as canvas from '@napi-rs/canvas'
import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { loadFonts, pagePicture, shelfContext, type FontBook, type Pages } from '@office/draw'
import { expect, it } from 'vitest'

const drawn = async () => ({
  canvas,
  fonts: await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url))),
  TextDecoder,
})
function done<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}
function harbour(fonts: FontBook): Pages {
  const deck = decks.create('Harbour', { context: shelfContext })
  done(
    deck.edit([
      { edit: 'addSlide', where: 'end', layout: 'Title Only', title: 'More ferries in spring' },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'rect',
        name: 'Pier',
        position: { x: 0, y: 0, width: 96, height: 54, rotation: 0, flipH: false, flipV: false },
      },
      { edit: 'setShapeStyle', shapes: ['Slide 1/Pier'], look: { fill: '#C00000', line: 'none' } },
    ]),
  )
  const copy = done(decks.importOffice(done(deck.exportOffice()).bytes, 'Harbour.pptx', { context: shelfContext }))
  return done(copy.pages(fonts))
}
async function dotsOf(bytes: Uint8Array) {
  const image = await canvas.loadImage(bytes),
    sheet = canvas.createCanvas(image.width, image.height),
    pen = sheet.getContext('2d')
  pen.drawImage(image, 0, 0)
  return {
    size: [image.width, image.height],
    at: (x: number, y: number) => [...pen.getImageData(x, y, 1, 1).data].slice(0, 3),
  }
}

it('T14 draws a slide of a saved deck as a picture with a canvas from the caller, without the server [cap:SL-64]', async () => {
  expect(typeof pagePicture).toBe('function')
  const its = await drawn(),
    { bytes, notExact } = done(await pagePicture(harbour(its.fonts), 0, its)),
    { size, at } = await dotsOf(bytes)
  expect(size).toEqual([1920, 1080])
  expect([at(20, 20), at(1900, 1060)]).toEqual([
    [192, 0, 0],
    [255, 255, 255],
  ])
  expect(notExact).toEqual([])
})
it('T14 takes the scale and the format that a program asks for [cap:SL-64]', async () => {
  const its = await drawn(),
    { bytes } = done(await pagePicture(harbour(its.fonts), 0, { ...its, scale: 0.5, format: 'jpeg' }))
  expect([bytes[0], bytes[1]]).toEqual([0xff, 0xd8])
  expect((await dotsOf(bytes)).size).toEqual([480, 270])
})
it('T14 refuses a page that is not there and a scale that draws nothing [cap:SL-64]', async () => {
  const its = await drawn(),
    pages = harbour(its.fonts),
    none: Pages = { count: 0, page: () => undefined, media: () => undefined }
  expect(await pagePicture(pages, 1, its)).toMatchObject({ message: 'There is no page 2. The last one is 1' })
  expect(await pagePicture(none, 0, its)).toMatchObject({ message: 'There is nothing to draw here' })
  for (const scale of [0, -1, Number.NaN])
    expect(await pagePicture(pages, 0, { ...its, scale })).toMatchObject({ refused: 'invalid' })
})
it('D10 names a picture that it cannot read and draws the rest of the page [cap:SL-64]', async () => {
  const frame = { x: 0, y: 0, width: 20, height: 20 },
    pages: Pages = {
      count: 1,
      page: () => ({
        title: 'Pier',
        width: 100,
        height: 50,
        instructions: [
          { kind: 'path', path: 'M0 0H40V40H0Z', fill: { kind: 'solid', colour: '#0000FF' } },
          { kind: 'picture', media: 'media/ferry.png', frame },
        ],
        notExact: [],
      }),
      media: () => ({ bytes: new Uint8Array([1, 2, 3]), type: 'image/png' }),
    },
    { bytes, notExact } = done(await pagePicture(pages, 0, { ...(await drawn()), scale: 1 }))
  expect(notExact).toEqual(['The picture ferry.png cannot be read, and is left out'])
  expect((await dotsOf(bytes)).at(10, 10)).toEqual([0, 0, 255])
})
