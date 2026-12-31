import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given } from '../server/changed-in-office.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn, listIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D10 inserts artwork, zooms, decodes the PNG rendition and replaces cropped media through the editor [cap:SL-20] [cap:SL-19] [cap:CMD-DECK-ADD-PICTURE] [cap:CMD-DECK-REPLACE-PICTURE]', async () => {
  const site = await Site.open({})
  try {
    const { boss, shared } = await site.found(),
      mcp = overMcp(await agentOf(boss), site.address)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Artwork', in: shared }))
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const { page, problems } = await site.as(boss, '/files/' + id)
    const slide = 'Slide 1'
    const see = async () =>
      listIn(
        await mcp.do('fetch', { id, what: 'object', place: slide }),
        'objects',
        Schema.Struct({
          place: Schema.String,
          picture: Schema.optional(
            Schema.Struct({
              rendition: Schema.String,
              crop: Schema.Struct({ left: Schema.Finite }),
              frame: Schema.Struct({ width: Schema.Finite, height: Schema.Finite }),
            }),
          ),
        }),
      ).filter((row) => row.picture !== undefined)
    const modes = async () => (await see()).map((row) => row.picture?.rendition)
    const art = {
      name: 'banner.svg',
      mimeType: 'image/svg+xml',
      buffer: Buffer.from(
        '<svg xmlns="http://www.w3.org/2000/svg" width="160" height="80"><rect width="160" height="80" fill="#ee1122"/></svg>',
      ),
    }
    await page.getByRole('button', { name: 'Picture', exact: true }).first().click({ timeout: 12000 })
    const file = page.getByLabel(/Choose a picture/)
    await file.setInputFiles(art, { timeout: 8000 })
    await until(modes, ['svg'], 12)
    const [entry] = await see()
    expect(entry?.picture).toMatchObject({ frame: { width: 120, height: 60 } })
    const pixels = () =>
      page
        .locator('.ao-slide-area canvas')
        .first()
        .evaluate((canvas) => {
          if (!(canvas instanceof HTMLCanvasElement)) return 0
          const data = canvas.getContext('2d')?.getImageData(0, 0, canvas.width, canvas.height).data
          if (data === undefined) return 0
          let count = 0
          for (let i = 0; i < data.length; i += 4)
            if (data[i] === 238 && data[i + 1] === 17 && data[i + 2] === 34) count++
          return count
        })
    await until(async () => (await pixels()) > 500, true, 12)
    const before = await pixels()
    await page
      .getByRole('button', { name: /^Zoom in/ })
      .first()
      .click({ timeout: 6000 })
    await until(async () => (await pixels()) > before, true, 10)
    const pack = OfficePackage.open(await given(boss, id))
    const png = pack.paths.find((path) => path.startsWith('ppt/media/') && pack.contentType(path) === 'image/png')
    const bitmap = pack.bytes(png ?? '')
    if (!bitmap) throw new Error('Missing alternate picture')
    const sample = await page.evaluate(async (bytes) => {
      const image = await createImageBitmap(new Blob([new Uint8Array(bytes)], { type: 'image/png' }))
      const canvas = new OffscreenCanvas(image.width, image.height),
        ctx = canvas.getContext('2d')
      ctx?.drawImage(image, 0, 0)
      image.close()
      return {
        width: canvas.width,
        height: canvas.height,
        color: Array.from(ctx?.getImageData(40, 30, 1, 1).data ?? []),
      }
    }, Array.from(bitmap))
    expect(sample).toEqual({ width: 160, height: 80, color: [238, 17, 34, 255] })
    const picture = entry?.place ?? ''
    await mcp.edit(id, [{ edit: 'cropPicture', picture, left: 0.25 }])
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(() => page.getByLabel(/^Off the left\s*%$/).inputValue({ timeout: 6000 }), '25', 8)
    const replace = page.getByRole('button', { name: 'Replace', exact: true })
    await replace.click({ timeout: 6000 })
    const wide = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR42mP4z8AARwzIHABvqgf5aN2vpwAAAABJRU5ErkJggg==',
      'base64',
    )
    await file.setInputFiles({ name: 'red.png', mimeType: 'image/png', buffer: wide }, { timeout: 6000 })
    await until(modes, ['bitmap'], 12)
    expect((await see())[0]?.picture).toEqual({
      rendition: 'bitmap',
      crop: { left: 0.25 },
      frame: { width: 90, height: 60 },
    })
    await until(pixels, 0, 8)
    await replace.click({ timeout: 6000 })
    await file.setInputFiles(art, { timeout: 6000 })
    await until(modes, ['svg'], 10)
    expect((await see())[0]?.picture).toEqual({
      rendition: 'svg',
      crop: { left: 0.25 },
      frame: { width: 90, height: 60 },
    })
    await until(async () => (await pixels()) > 500, true, 10)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
