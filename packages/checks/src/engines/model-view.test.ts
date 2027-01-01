import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { loadFonts } from '@office/draw'
import { at, attribute, checkPackage, everyElement, inflated, OfficePackage } from '@office/ooxml'
import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { TryDeck } from '../decks/try-deck.ts'
import { bothOrders } from '../decks/two-authors.ts'

const blank = { edit: 'addSlide', layout: 'Blank', where: 'end' } as const
const place = 'Slide 1/Fin'
const vertex = (x: number, y: number, z = 0) => ({ x, y, z })
const triangle = (a: number, b: number, c: number) => ({ a, b, c })
const asset = {
  vertices: [vertex(-1, -0.5), vertex(1, -0.5), vertex(-1, 0.5)],
  triangles: [triangle(0, 1, 2)],
  colour: '#0077BB',
}
const position = { x: 20, y: 20, width: 320, height: 320 }
const camera = { distance: 4, fieldOfView: 45 }
const create = {
  edit: 'setModelView' as const,
  action: 'create' as const,
  slide: 'Slide 1',
  name: 'Fin',
  position,
  asset,
  camera,
  rotation: vertex(0, 0),
}
const turn = { edit: 'setModelView' as const, action: 'view' as const, model: place, rotation: vertex(0, 0, 90) }
const zoom = {
  edit: 'setModelView' as const,
  action: 'view' as const,
  model: place,
  camera: { distance: 8, fieldOfView: 45 },
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Show = ReturnType<typeof decks.create>
const inspect = (show: Show, where = place) => done(show.read({ what: 'object', place: where })).objects?.[0]
function open() {
  const host = new TryDeck()
  host.does(blank)
  return { host, show: decks.open(host.save(), { context: host.context }) }
}
function coverage(bytes: Uint8Array) {
  const data = Buffer.from(bytes)
  expect(data.subarray(0, 8).toString('hex')).toBe('89504e470d0a1a0a')
  const width = data.readUInt32BE(16),
    height = data.readUInt32BE(20),
    stride = width * 4 + 1
  const pixels = inflated(data.subarray(41, 41 + data.readUInt32BE(33)), height * stride)
  if (!pixels) throw new Error('Unreadable PNG')
  let left = width,
    right = 0,
    top = height,
    bottom = 0,
    area = 0
  for (let y = 0; y < height; y++)
    for (let x = 0; x < width; x++) {
      if (pixels[y * stride + 4 * x + 4] === 255) {
        left = Math.min(left, x)
        top = Math.min(top, y)
        right = Math.max(right, x)
        bottom = Math.max(bottom, y)
        area++
      }
    }
  return { width: right - left + 1, height: bottom - top + 1, area, pixels }
}
function saved(show: Show) {
  const pack = OfficePackage.open(done(show.exportOffice()).bytes)
  expect(checkPackage(pack)).toEqual([])
  const path = pack.paths.find((p) => /^ppt\/slides\/[^/]+\.xml$/.test(p)) ?? ''
  const tree = pack.xml(path)
  if (!tree) throw new Error('Missing slide')
  const alt = [...everyElement(tree)].find((n) => n.name === 'mc:AlternateContent')
  const model = at(alt, 'mc:Choice', 'p:graphicFrame', 'a:graphic', 'a:graphicData', 'am3d:model3d')
  const picture = at(alt, 'mc:Fallback', 'p:pic', 'p:blipFill', 'a:blip')
  const raster = at(model, 'am3d:raster', 'am3d:blip')
  expect(attribute(raster, 'r:embed')).toBe(attribute(picture, 'r:embed'))
  const part = (id: string | undefined, kind: string) =>
    pack.relations(path).find((r) => !r.external && r.type.endsWith('/' + kind) && r.id === id)?.target ?? ''
  const glb = part(attribute(model, 'r:embed'), 'model3d'),
    png = part(attribute(picture, 'r:embed'), 'image')
  expect(pack.contentType(glb)).toBe('model/gltf-binary')
  expect(pack.contentType(png)).toBe('image/png')
  const bytes = Buffer.from(pack.bytes(glb) ?? [])
  expect(bytes.subarray(0, 4).toString()).toBe('glTF')
  expect(bytes.readUInt32LE(4)).toBe(2)
  expect(bytes.readUInt32LE(8)).toBe(bytes.length)
  const offset = 20 + bytes.readUInt32LE(12)
  expect(Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(bytes.subarray(20, offset).toString()))).toMatchObject({
    asset: { version: '2.0' },
    accessors: [
      { componentType: 5126, type: 'VEC3' },
      { componentType: 5123, type: 'SCALAR' },
    ],
  })
  expect(bytes.readFloatLE(offset + 8)).toBe(-1)
  expect(bytes.readFloatLE(offset + 12)).toBe(-0.5)
  return {
    pack,
    png,
    glb,
    bytes,
    rotation: attribute(at(model, 'am3d:trans', 'am3d:rot'), 'az'),
    distance: attribute(at(model, 'am3d:camera', 'am3d:pos'), 'z'),
    ...coverage(pack.bytes(png) ?? new Uint8Array()),
  }
}
it('D04 D10 renders a rotated model and a zoomed fallback with the same embedded mesh through PPTX and snapshot reopen [cap:SL-28] [cap:CMD-DECK-SET-MODEL-VIEW]', async () => {
  const { show, host } = open()
  try {
    expect(show.edit([create])).not.toHaveProperty('refused')
    const original = saved(show)
    expect(original.width).toBeGreaterThan(original.height * 1.9)
    expect(original.area).toBeGreaterThan(500)
    expect(inspect(show)).toMatchObject({
      model3d: { asset, camera, rotation: create.rotation, fallback: 'png', format: 'glb' },
    })
    done(show.edit([turn]))
    const rotated = saved(show)
    expect(rotated.height).toBeGreaterThan(rotated.width * 1.9)
    expect(rotated.rotation).toBe('5400000')
    expect(rotated.bytes).toEqual(original.bytes)
    done(show.edit([zoom]))
    const distant = saved(show)
    expect(distant.distance).toBe('288000000')
    expect(distant.area / rotated.area).toBeCloseTo(0.25, 1)
    expect(distant.bytes).toEqual(original.bytes)
    done(show.undo())
    expect(saved(show).pixels).toEqual(rotated.pixels)
    done(show.redo())
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
    for (const copy of [
      decks.open(done(show.save()), { context: host.context }),
      done(decks.importOffice(distant.pack.save(), 'Model.pptx', { context: host.context })),
    ]) {
      try {
        expect(inspect(copy)).toMatchObject({ model3d: { asset, rotation: turn.rotation, camera: zoom.camera } })
        const pages = done(copy.pages(fonts))
        expect(JSON.stringify(pages.page(0))).toContain(distant.png)
        expect(pages.media(distant.png)?.type).toBe('image/png')
        done(copy.edit([{ ...turn, rotation: create.rotation, camera }]))
        expect(saved(copy).pixels).toEqual(original.pixels)
      } finally {
        copy.dispose()
      }
    }
  } finally {
    show.dispose()
  }
})
it('D10 edits the copied model without changing the first camera and keeps a foreign model untouched [cap:SL-28] [cap:CMD-DECK-SET-MODEL-VIEW]', () => {
  const { show, host } = open()
  try {
    expect(show.edit([create])).not.toHaveProperty('refused')
    const { pack, glb } = saved(show)
    done(show.edit([blank, { edit: 'copyShapes', shapes: [place], to: 'Slide 2' }, { ...turn, model: 'Slide 2/Fin' }]))
    expect(inspect(show)).toMatchObject({ model3d: { rotation: create.rotation } })
    expect(inspect(show, 'Slide 2/Fin')).toMatchObject({ model3d: { rotation: turn.rotation } })
    expect(saved(show).pack.paths.filter((path) => path.endsWith('.glb'))).toHaveLength(1)
    const bytes = pack.bytes(glb)?.slice()
    if (!bytes) throw new Error('Missing GLB')
    bytes[0] = 0
    pack.setBytes(glb, bytes)
    const foreign = done(decks.importOffice(pack.save(), 'Unsupported.pptx', { context: host.context }))
    try {
      const prior = done(foreign.save())
      expect(foreign.edit([turn])).toHaveProperty('refused', 'unsupported')
      expect(done(foreign.save())).toEqual(prior)
    } finally {
      foreign.dispose()
    }
  } finally {
    show.dispose()
  }
})
it('D10 rejects invalid faces and empty projections and detects concurrent view changes [cap:SL-28] [cap:CMD-DECK-SET-MODEL-VIEW]', () => {
  const start = new TryDeck()
  start.does(blank)
  const before = start.save()
  for (const bad of [
    { asset: { ...asset, triangles: [triangle(0, 0, 1)] } },
    { asset: { ...asset, triangles: [triangle(0, 1, 3)] } },
    { asset: { ...asset, vertices: [vertex(0, 0), vertex(0, 0.5), vertex(0, 1)] } },
    { asset: { ...asset, vertices: [vertex(Infinity, 0), vertex(0, 0.5), vertex(0, 1)] } },
    { rotation: vertex(0, 90) },
    { position: { ...position, width: 10 } },
    { camera: { ...camera, fieldOfView: 0 } },
  ])
    expect(start.tries({ ...create, ...bad })).toHaveProperty('refused', 'invalid')
  expect(start.save()).toEqual(before)
  expect(start.tries(create)).not.toHaveProperty('refused')
  const made = start.save()
  expect(start.tries({ ...zoom, camera: undefined })).toHaveProperty('refused', 'invalid')
  expect(start.save()).toEqual(made)
  expect(bothOrders(made, [turn], [zoom])).toMatchObject({ clash: true })
  expect(bothOrders(made, [turn], [{ edit: 'deleteShapes', shapes: [place] }])).toMatchObject({ clash: true })
})
it('D10 occludes the farther triangle regardless of face order during perspective projection [cap:SL-28] [cap:CMD-DECK-SET-MODEL-VIEW]', () => {
  const { show } = open()
  try {
    const triangles = [triangle(0, 1, 2), triangle(3, 4, 5)]
    const vertices = [...asset.vertices, vertex(-1, -0.5, -1), vertex(1, -0.5, 0), vertex(-1, 0.5, -1)]
    expect(show.edit([create])).not.toHaveProperty('refused')
    const front = saved(show)
    for (const faces of [triangles, [...triangles].reverse()]) {
      done(
        show.edit([
          { edit: 'deleteShapes', shapes: [place] },
          { ...create, asset: { ...asset, vertices, triangles: faces } },
        ]),
      )
      expect(saved(show).pixels).toEqual(front.pixels)
    }
  } finally {
    show.dispose()
  }
})
