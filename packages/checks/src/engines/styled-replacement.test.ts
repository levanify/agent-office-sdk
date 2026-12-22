import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { at, attribute, childrenOf, checkPackage, everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const picture = 'Slide 1/Mark'
function host() {
  let next = 0
  const files = new Map([
    [
      'first',
      new Uint8Array(
        Buffer.from(
          'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR42mP4z8AARwzIHABvqgf5aN2vpwAAAABJRU5ErkJggg==',
          'base64',
        ),
      ),
    ],
    [
      'next',
      new Uint8Array(
        Buffer.from(
          'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
          'base64',
        ),
      ),
    ],
    [
      'vector',
      new TextEncoder().encode(
        '<svg xmlns="http://www.w3.org/2000/svg" width="40" height="20"><rect width="40" height="20" fill="red"/></svg>',
      ),
    ],
  ])
  return {
    context: () => ({
      now: '2026-12-22T10:10:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: (id: string) => files.get(id),
    }),
  }
}
type Show = ReturnType<typeof decks.create>
const saved = (show: Show) => done(show.exportOffice()).bytes
const previous = { edit: 'replacePicture', picture, upload: 'first', svg: 'vector' } as const
const update = { edit: 'replacePicture', picture, upload: 'next' } as const
function inspect(show: Show) {
  const pack = OfficePackage.open(saved(show))
  expect(checkPackage(pack)).toEqual([])
  const path = pack.paths.find((item) => /^ppt\/slides\/[^/]+\.xml$/.test(item)) ?? ''
  const slide = pack.xml(path)
  if (!slide) throw new Error('Missing slide')
  const image = [...everyElement(slide)].find((item) => item.name === 'a:blip')
  const ids = pack.relations(path).filter((link) => link.type.endsWith('/image') && !link.external)
  return { pack, path, xml: pack.text(path) ?? '', image, extensions: childrenOf(at(image, 'a:extLst'), 'a:ext'), ids }
}
function imported(linked: boolean) {
  const show = decks.create('Effects', host())
  try {
    done(
      show.edit([
        { edit: 'addSlide', layout: 'Blank', where: 'end' },
        {
          edit: 'addPicture',
          at: 'Slide 1',
          upload: 'first',
          svg: 'vector',
          name: 'Mark',
          description: 'Banner',
          position: { x: 30, y: 30, width: 120 },
        },
        {
          edit: 'setShapeStyle',
          shapes: [picture],
          look: { filter: 'grayscale', glow: { radius: 8, colour: '#117744' } },
        },
      ]),
    )
    const { pack, path, xml, image } = inspect(show)
    const relation = attribute(image, 'r:embed')
    const extension =
      '<a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">' +
      (linked
        ? '<a14:imgProps><a14:imgLayer r:embed="' + relation + '"/></a14:imgProps>'
        : '<a14:useLocalDpi val="0"/>') +
      '</a:ext>'
    const original = xml
      .replace('<a:grayscl/>', '<a:lum bright="25000"/><a:grayscl/>')
      .replace('<a:extLst>', '<a:extLst>' + extension)
    expect(original).toContain('a:lum')
    expect(original).toContain('a14:')
    pack.setBytes(path, new TextEncoder().encode(original))
    return done(decks.importOffice(pack.save(), 'Mark.pptx', host()))
  } finally {
    show.dispose()
  }
}
it('D10 retains imported and authored picture treatments when replacing SVG and bitmap media [cap:SL-19] [cap:SL-20] [cap:SL-21] [cap:SL-21-EXT] [cap:CMD-DECK-REPLACE-PICTURE]', () => {
  const show = imported(false)
  try {
    const check = (rendition: 'bitmap' | 'svg') => {
      expect(done(show.read({ what: 'object', place: picture })).objects).toMatchObject([
        { picture: { rendition, effects: { filter: 'grayscale', glow: { radius: 8 } } } },
      ])
      const { image, extensions, ids } = inspect(show)
      expect(attribute(at(image, 'a:lum'), 'bright')).toBe('25000')
      expect(at(image, 'a:grayscl')).toBeDefined()
      expect(attribute(at(extensions[0], 'a14:useLocalDpi'), 'val')).toBe('0')
      expect(extensions).toHaveLength(rendition === 'bitmap' ? 1 : 2)
      expect(ids.some((id) => id.target.endsWith('.svg'))).toBe(rendition === 'svg')
    }
    check('svg')
    done(show.edit([update]))
    check('bitmap')
    done(show.undo())
    check('svg')
    done(show.redo())
    check('bitmap')
    done(show.edit([previous]))
    check('svg')
  } finally {
    show.dispose()
  }
})
it('D10 refuses to reuse a separate imported layer when switching the picture source [cap:SL-19] [cap:SL-21] [cap:SL-21-EXT] [cap:CMD-DECK-REPLACE-PICTURE]', () => {
  const show = imported(true)
  try {
    const before = done(show.save())
    expect(show.edit([update])).toHaveProperty('refused', 'unsupported')
    expect(done(show.save())).toEqual(before)
    expect(inspect(show).xml).toContain('a14:imgLayer')
  } finally {
    show.dispose()
  }
})
