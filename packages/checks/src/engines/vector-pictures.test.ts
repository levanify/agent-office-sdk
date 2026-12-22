import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { loadFonts } from '@office/draw'
import { at, attribute, checkPackage, everyElement, OfficePackage, readXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'

const art =
  '<svg xmlns="http://www.w3.org/2000/svg" width="40" height="20" viewBox="0 0 40 20"><g fill="#ff0000"><path d="M0 0H40V20H0Z"/></g></svg>'
const red = () =>
  new Uint8Array(
    Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR42mP4z8AARwzIHABvqgf5aN2vpwAAAABJRU5ErkJggg==',
      'base64',
    ),
  )
const square = () =>
  new Uint8Array(
    Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
      'base64',
    ),
  )
const encoded = (value: string) => new TextEncoder().encode(value)
function host() {
  let next = 0
  const files = new Map([
    ['art', encoded(art)],
    ['red', red()],
    ['square', square()],
  ])
  return {
    files,
    context: () => ({
      now: '2026-12-22T10:10:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: (id: string) => files.get(id),
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Show = ReturnType<typeof decks.create>
const slide = { edit: 'addSlide', layout: 'Blank', where: 'end' } as const
const add = {
  edit: 'addPicture',
  at: 'Slide 1',
  name: 'Mark',
  upload: 'red',
  description: 'Red banner',
  position: { x: 10, y: 20, width: 120 },
} as const
const picture = 'Slide 1/Mark'
const replace = { edit: 'replacePicture', picture, upload: 'red', svg: 'art' } as const
const exported = (show: Show) => done(show.exportOffice()).bytes
const read = (show: Show) => done(show.read({ what: 'object', place: picture })).objects
const vector = { picture: { rendition: 'svg', frame: { x: 10, y: 20, width: 120, height: 60 } } }
function pair(show: Show) {
  const pack = OfficePackage.open(exported(show))
  expect(checkPackage(pack)).toEqual([])
  const path = pack.paths.find((item) => /^ppt\/slides\/[^/]+\.xml$/.test(item)) ?? ''
  const tree = pack.xml(path)
  if (!tree) throw new Error('Slide was not saved')
  const blip = [...everyElement(tree)].find((e) => e.name === 'a:blip')
  const extension = at(blip, 'a:extLst', 'a:ext')
  expect(attribute(extension, 'uri')).toBe('{96DAC541-7B7A-43D3-8B79-37D633B846F1}')
  const image = (id: string | undefined) =>
    pack.relations(path).find((link) => link.id === id && !link.external && link.type.endsWith('/image'))?.target ?? ''
  const raster = image(attribute(blip, 'r:embed'))
  const svg = image(attribute(at(extension, 'asvg:svgBlip'), 'r:embed'))
  expect(pack.contentType(raster)).toBe('image/png')
  expect(pack.bytes(raster)).toEqual(red())
  expect(pack.contentType(svg)).toBe('image/svg+xml')
  expect(readXml(pack.text(svg) ?? '')).toEqual(readXml(art))
  return { pack, svg }
}
it('D10 saves both SVG and PNG relationships and displays the vector after reopening [cap:SL-20] [cap:CMD-DECK-ADD-PICTURE]', async () => {
  const show = decks.create('Logo', host())
  try {
    const result = show.edit([slide, { ...add, svg: 'art' }])
    expect(result).not.toHaveProperty('refused')
    expect(read(show)).toMatchObject([vector])
    pair(show)
    const saved = decks.open(done(show.save()), host())
    try {
      expect(read(saved)).toMatchObject([vector])
      pair(saved)
    } finally {
      saved.dispose()
    }
    const reopened = done(decks.importOffice(exported(show), 'Logo.pptx', host()))
    try {
      expect(done(reopened.read({ what: 'content', place: picture })).text).toMatchObject([vector])
      const { pack, svg } = pair(reopened)
      const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
      const pages = done(reopened.pages(fonts))
      expect(JSON.stringify(pages.page(0))).toContain(JSON.stringify(svg))
      expect(pages.media(svg)?.type).toBe('image/svg+xml')
      pack.setBytes(svg, encoded(art.replace('<g ', '<g class="unknown" ')))
      const fallback = done(decks.importOffice(pack.save(), 'Fallback.pptx', host()))
      try {
        expect(read(fallback)).toMatchObject([{ picture: { rendition: 'bitmapFallback' } }])
        const painted = JSON.stringify(done(fallback.pages(fonts)).page(0))
        expect(painted).toContain('.png')
        expect(painted).not.toContain('.svg')
      } finally {
        fallback.dispose()
      }
    } finally {
      reopened.dispose()
    }
  } finally {
    show.dispose()
  }
})
it('D10 replaces a bitmap with vector art and removes the old vector when switching back through history [cap:SL-20] [cap:CMD-DECK-REPLACE-PICTURE]', () => {
  const show = decks.create('Logo', host())
  try {
    done(show.edit([slide, add]))
    const result = show.edit([replace])
    expect(result).not.toHaveProperty('refused')
    expect(read(show)).toMatchObject([vector])
    pair(show)
    const bitmap = [{ picture: { rendition: 'bitmap' } }]
    done(show.undo())
    expect(read(show)).toMatchObject(bitmap)
    done(show.redo())
    expect(read(show)).toMatchObject([vector])
    done(show.edit([{ edit: 'replacePicture', picture, upload: 'square' }]))
    expect(read(show)).toMatchObject(bitmap)
    const saved = OfficePackage.open(exported(show))
    const path = saved.paths.find((item) => /^ppt\/slides\/[^/]+\.xml$/.test(item)) ?? ''
    expect(saved.text(path)).not.toContain('svgBlip')
    expect(saved.relations(path).some((link) => link.target.endsWith('.svg'))).toBe(false)
    done(show.undo())
    pair(show)
  } finally {
    show.dispose()
  }
})
it('D10 refuses unsupported vector markup and mismatched alternate images without leaving partial edits [cap:SL-20] [cap:CMD-DECK-ADD-PICTURE] [cap:CMD-DECK-REPLACE-PICTURE]', () => {
  const source = host(),
    show = decks.create('Logo', source)
  try {
    done(show.edit([slide, add]))
    const before = done(show.save())
    for (const value of [
      art.replace('width="40"', 'width="4097"'),
      art.replace('height="20"', 'height="0"'),
      art.replace('width="40"', 'width="40%"'),
      art.replace('viewBox="0 0 40 20"', 'viewBox="0 0 0 20"'),
      art.replace('fill="#ff0000"', 'fill="url(#paint)"'),
      art.replace('<g ', '<g onload="" '),
      art.replace('<g ', '<g href="#here" '),
      art.replace('<g ', '<g style="fill:red" '),
      art.replace('</g>', '<image href="https://example.invalid/art.png"/></g>'),
      art.replace('</g>', '<foreignObject/></g>'),
      art.replace('</g>', '<script/></g>'),
      art.replace('</g>', '<g>'.repeat(34) + '</g>'.repeat(34) + '</g>'),
      art.replace('</g>', '<circle/>'.repeat(1024) + '</g>'),
      art + ' '.repeat(1048576),
      art.slice(0, -6),
      '<!DOCTYPE svg>' + art,
      '<?xml-stylesheet href="#here"?>' + art,
    ]) {
      source.files.set('bad', encoded(value))
      for (const command of [
        { ...add, svg: 'bad' },
        { ...replace, svg: 'bad' },
      ]) {
        expect(show.edit([command])).toHaveProperty('refused', 'invalid')
      }
    }
    for (const command of [
      { ...replace, upload: 'square' },
      { ...replace, svg: 'gone' },
      { ...replace, svg: 'red' },
    ]) {
      expect(show.edit([command])).toHaveProperty('refused', 'invalid')
    }
    expect(done(show.save())).toEqual(before)
    expect(read(show)).toMatchObject([{ picture: { rendition: 'bitmap' } }])
  } finally {
    show.dispose()
  }
})
