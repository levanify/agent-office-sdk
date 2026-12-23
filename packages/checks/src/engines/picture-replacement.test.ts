import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { at, attribute, checkPackage, everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'

function bitmap(rows: number, shade: number) {
  const bytes = new Uint8Array(54 + 12 * rows),
    view = new DataView(bytes.buffer)
  bytes.set([66, 77])
  for (const [offset, n] of [
    [2, bytes.length],
    [10, 54],
    [14, 40],
    [18, 4],
    [22, rows],
    [34, 12 * rows],
  ] as const)
    view.setUint32(offset, n, true)
  view.setUint16(26, 1, true)
  view.setUint16(28, 24, true)
  bytes.fill(shade, 54)
  return bytes
}
function host() {
  let next = 0
  const images = new Map([
    ['first', bitmap(2, 80)],
    ['wide', bitmap(2, 150)],
    ['square', bitmap(4, 210)],
    ['invalid', new Uint8Array(8)],
  ])
  return {
    context: () => ({
      now: '2026-12-20T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: (id: string) => images.get(id),
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Show = ReturnType<typeof decks.create>
const picture = 'Slide 1/Photo'
const crop = { left: 0.25, right: 0.125, top: 0.125, bottom: 0.375 }
const cut = { x: 80, y: 30, width: 100, height: 40 }
const fitted = { x: 105, y: 30, width: 50, height: 40 }
const original = { x: 260, y: 20, width: 160, height: 80 }
const uncut = { left: 0, right: 0, top: 0, bottom: 0 }
const angled = { rotation: 90, flipH: true, flipV: false }
const initial = () => {
  const show = decks.create('Pictures', host())
  done(
    show.edit([
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'addPicture',
        at: 'Slide 1',
        name: 'Photo',
        upload: 'first',
        description: 'First',
        position: { x: 40, y: 20, width: 160 },
      },
      {
        edit: 'addPicture',
        at: 'Slide 1',
        name: 'Duplicate',
        upload: 'first',
        description: 'Copy',
        position: { x: 260, y: 20, width: 160 },
      },
      { edit: 'cropPicture', picture, ...crop },
      { edit: 'setPosition', shapes: [picture], rotation: 90, flipH: true },
    ]),
  )
  return show
}
const exported = (show: Show) => done(show.exportOffice()).bytes
function slidePath(pack: OfficePackage) {
  const path = pack.paths.find((item) => /^ppt\/slides\/[^/]+\.xml$/.test(item))
  if (path === undefined) throw new Error('Missing slide')
  return path
}
function inspect(show: Show, name: string) {
  const pack = OfficePackage.open(exported(show))
  expect(checkPackage(pack)).toEqual([])
  const path = slidePath(pack),
    slide = pack.xml(path)
  if (!slide) throw new Error('Missing picture slide')
  const photo = [...everyElement(slide)].find(
    (e) => e.name === 'p:pic' && attribute(at(e, 'p:nvPicPr', 'p:cNvPr'), 'name') === name,
  )
  if (!photo) throw new Error('Missing picture ' + name)
  const rect = at(photo, 'p:blipFill', 'a:srcRect')
  const share = (key: string) => Number(attribute(rect, key) ?? 0) / 100000
  const position = at(photo, 'p:spPr', 'a:xfrm')
  const points = (part: string, key: string) => Number(attribute(at(position, part), key)) / 12700
  const relation = attribute(at(photo, 'p:blipFill', 'a:blip'), 'r:embed')
  const media = pack.relations(path).find((link) => link.id === relation && !link.external)
  if (!media) throw new Error('Missing picture relationship')
  return {
    crop: { left: share('l'), top: share('t'), right: share('r'), bottom: share('b') },
    frame: {
      x: points('a:off', 'x'),
      y: points('a:off', 'y'),
      width: points('a:ext', 'cx'),
      height: points('a:ext', 'cy'),
      rotation: Number(attribute(position, 'rot') ?? 0) / 60000,
      flipH: attribute(position, 'flipH') === '1',
      flipV: attribute(position, 'flipV') === '1',
    },
    description: attribute(at(photo, 'p:nvPicPr', 'p:cNvPr'), 'descr'),
    bytes: pack.bytes(media.target),
  }
}

it('D10 preserves a cropped bitmap on replacement through undo, redo and independent PPTX relationships [cap:SL-19] [cap:CMD-DECK-REPLACE-PICTURE]', () => {
  const show = initial()
  try {
    const before = inspect(show, 'Photo'),
      duplicate = inspect(show, 'Duplicate')
    expect(before).toEqual({ frame: { ...cut, ...angled }, crop, description: 'First', bytes: bitmap(2, 80) })
    expect(duplicate).toMatchObject({ frame: original, crop: uncut, description: 'Copy', bytes: bitmap(2, 80) })
    done(show.edit([{ edit: 'replacePicture', picture, upload: 'wide' }]))
    expect(inspect(show, 'Photo')).toEqual({ ...before, bytes: bitmap(2, 150) })
    done(show.undo())
    expect(inspect(show, 'Photo')).toEqual(before)
    done(show.redo())
    expect(inspect(show, 'Photo')).toEqual({ ...before, bytes: bitmap(2, 150) })
    done(show.edit([{ edit: 'replacePicture', picture, upload: 'square', description: 'New' }]))
    const after = { frame: { ...fitted, ...angled }, crop, description: 'New', bytes: bitmap(4, 210) }
    expect(inspect(show, 'Photo')).toEqual(after)
    const saved = decks.open(done(show.save()), host())
    try {
      expect(inspect(saved, 'Photo')).toEqual(after)
    } finally {
      saved.dispose()
    }
    const imported = done(decks.importOffice(exported(show), 'Pictures.pptx', host()))
    try {
      expect(inspect(imported, 'Photo')).toEqual(after)
      expect(inspect(imported, 'Duplicate')).toEqual(duplicate)
      done(imported.edit([{ edit: 'replacePicture', picture: 'Slide 1/Duplicate', upload: 'square' }]))
      expect(inspect(imported, 'Duplicate')).toMatchObject({
        frame: { x: 300, y: 20, width: 80, height: 80 },
        crop: uncut,
        description: 'Copy',
        bytes: bitmap(4, 210),
      })
      expect(inspect(imported, 'Photo')).toEqual(after)
    } finally {
      imported.dispose()
    }
  } finally {
    show.dispose()
  }
})

it('D10 exposes the cropped frame on slide, object and content reads [cap:SL-19]', () => {
  const show = initial()
  try {
    const see = (frame: typeof cut, text: string) => {
      const entry = { place: picture, text, picture: { crop, frame: { ...frame, ...angled } } }
      expect(done(show.read({ what: 'object', place: picture })).objects).toMatchObject([entry])
      expect(done(show.read({ what: 'content', place: picture })).text).toMatchObject([entry])
      expect(
        done(show.read({ what: 'object', place: 'Slide 1' })).objects?.find((item) => item.place === picture),
      ).toMatchObject(entry)
    }
    see(cut, 'First')
    done(show.edit([{ edit: 'replacePicture', picture, upload: 'square', description: 'New' }]))
    see(fitted, 'New')
    done(show.undo())
    see(cut, 'First')
  } finally {
    show.dispose()
  }
})

it('D10 refuses missing assets, nonpictures and empty imported crops without changing the deck [cap:SL-19] [cap:CMD-DECK-REPLACE-PICTURE]', () => {
  const show = initial()
  try {
    const before = done(show.save())
    for (const upload of ['missing', 'invalid'])
      expect(show.edit([{ edit: 'replacePicture', picture, upload }])).toHaveProperty('refused', 'invalid')
    expect(show.edit([{ edit: 'replacePicture', picture: 'Slide 1', upload: 'square' }])).toHaveProperty('refused')
    expect(done(show.save())).toEqual(before)
    const pack = OfficePackage.open(exported(show)),
      path = slidePath(pack)
    const xml = pack.text(path) ?? ''
    expect(xml).toContain('l="25000"')
    pack.setBytes(path, new TextEncoder().encode(xml.replace('l="25000"', 'l="100000"')))
    const imported = done(decks.importOffice(pack.save(), 'Empty.pptx', host()))
    try {
      const saved = done(imported.save())
      expect(imported.edit([{ edit: 'replacePicture', picture, upload: 'square' }])).toHaveProperty(
        'refused',
        'invalid',
      )
      expect(done(imported.save())).toEqual(saved)
    } finally {
      imported.dispose()
    }
  } finally {
    show.dispose()
  }
})
