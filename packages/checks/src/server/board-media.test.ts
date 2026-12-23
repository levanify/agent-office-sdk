import { boardPowerPoint } from '@office/board'
import { readDeck, shapesOn } from '@office/deck'
import { pictureSize } from '@office/draw'
import { faultsOfFile, unpackFiles } from '@office/ooxml'
import { actionClient } from '@office/core'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { good } from './test-office.ts'
import { layoutHost } from './board-layout-host.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

async function exercise(surface: 'sdk' | 'http' | 'mcp', via: Parameters<typeof layoutHost>[1]) {
  const host = await layoutHost(surface, via, [
    'insertPicture',
    'resizePicture',
    'drawStroke',
    'setInkPoint',
    'lockFrame',
  ])
  try {
    const image = new Uint8Array(62)
    image.set([66, 77, 62])
    image.set([54, 0, 0, 0, 40, 0, 0, 0, 2, 0, 0, 0, 1, 0, 0, 0, 1, 0, 24, 0], 10)
    image.set([0, 0, 255, 255, 0, 0], 54)
    const upload = await host.uploadImage(image, false)
    const insert = { edit: 'insertPicture', x: 10, y: 20, width: 180, label: 'Badge', upload }
    const denied = z.object({ refused: z.string() })
    const foreign = await host.uploadImage(image, true)
    host.record(
      'insertPicture foreign upload',
      'invalid',
      denied.parse(await host.attempt({ ...insert, upload: foreign })).refused,
    )
    const remove = await host.apply(insert, { ...insert, width: -1 }, 1)
    const picture = z.string().parse((await host.inspect()).objects?.[0]?.id)
    host.record('insertPicture private source', 'not_found', await host.outsideRead(picture))
    const dimensions = async () => {
      const item = (await host.mediaAt(picture)).objects?.[0]
      return [
        item?.id === picture,
        item?.frame?.width,
        item?.frame?.height,
        item?.frame?.picture,
        JSON.stringify(item).includes(upload),
      ]
    }
    const metadata = { type: 'image/bmp', across: 2, down: 1 }
    host.record('insertPicture original', [true, 180, 90, metadata, false], await dimensions())
    const resize = { edit: 'resizePicture', id: picture, width: 220 }
    const shrink = await host.apply(resize, { ...resize, width: 0 }, 2)
    host.record('resizePicture proportions', [true, 220, 110, metadata, false], await dimensions())
    host.record(
      'resizePicture inherited policy',
      'locked',
      denied.parse(await host.attempt({ edit: 'lockFrame', id: picture, locked: true }, resize)).refused,
    )
    const samples = [
      { x: 16, y: 12, pressure: 1 },
      { x: 54, y: 88, pressure: 0.5 },
      { x: 94, y: 24, pressure: 0.25 },
    ]
    const draw = { edit: 'drawStroke', width: 8, colour: '#224488', samples }
    const erase = await host.apply(draw, { ...draw, samples: samples.slice(0, 1) }, 3)
    const outlined = (await host.inspect()).objects?.[1]
    const ink = z.string().parse(outlined?.id)
    host.record('drawStroke private samples', 'not_found', await host.outsideRead(ink))
    const listed = { colour: '#224488', width: 8, count: 3 }
    host.record('drawStroke bounded list', listed, outlined?.frame?.ink)
    const sample = (x: number, y: number, pressure: number) => ({ x, y, pressure })
    const values = async () => (await host.mediaAt(ink)).objects?.[0]?.frame?.ink?.samples
    const first = sample(4, 4, 1),
      middle = sample(42, 80, 0.5),
      last = sample(82, 16, 0.25)
    host.record('drawStroke local samples', [first, middle, last], await values())
    const moved = sample(42, 72, 0.8)
    const correct = { edit: 'setInkPoint', id: ink, index: 1, ...moved }
    const restore = await host.apply(correct, { ...correct, pressure: 2 }, 4)
    host.record('setInkPoint sample', [first, moved, last], await values())
    host.record(
      'setInkPoint lock',
      'locked',
      denied.parse(await host.attempt({ edit: 'lockFrame', id: ink, locked: true }, correct)).refused,
    )
    await host.restart()
    host.record('resizePicture reopen', [true, 220, 110, metadata, false], await dimensions())
    host.record('setInkPoint reopen', [first, moved, last], await values())
    const request = good(boardPowerPoint({ frames: [picture, ink], scale: 1 }))
    const { bytes, warnings } = await host.exportMedia(request.place)
    expect(faultsOfFile(bytes)).toEqual([])
    const { deck } = readDeck(bytes, 'Images')
    const slides = deck.slides.map((slide) => shapesOn(deck.tree(slide.path)).map((item) => item.kind))
    const assets = [...unpackFiles(bytes)]
      .filter(([name]) => name.startsWith('ppt/media/'))
      .map(([, bytes]) => pictureSize(bytes))
    host.record(
      'insertPicture PowerPoint',
      ['picture', true, true],
      [
        slides[0]?.[0],
        assets.some((item) => item !== undefined && item.across === 2 * item.down),
        warnings[0]?.includes('Board artwork'),
      ],
    )
    host.record(
      'drawStroke PowerPoint',
      ['picture', true, true],
      [
        slides[1]?.[0],
        assets.some((item) => item !== undefined && item.across !== 2 * item.down),
        warnings[1]?.includes('Board artwork'),
      ],
    )
    await restore()
    host.record('setInkPoint restore', [first, middle, last], await values())
    await erase()
    await shrink()
    await remove()
    host.record('drawStroke no residual objects', [], (await host.inspect()).objects)
    return host.finish('BO09_OBSERVATIONS')
  } finally {
    await host.close()
  }
}

it('T13 A02 edits and exports a Board picture and pressure stroke across restart through the installed client [cap:BO-09] [cap:BO-10] [cap:CMD-BOARD-INSERT-PICTURE] [cap:CMD-BOARD-RESIZE-PICTURE] [cap:CMD-BOARD-DRAW-STROKE] [cap:CMD-BOARD-SET-INK-POINT]', async () => {
  await withInstalledClient(async (connect) => expect(await exercise('sdk', () => connect)).toHaveLength(44))
}, 120_000)
it('T16 A02 edits and exports a Board picture and pressure stroke across restart through HTTP and MCP [cap:BO-09] [cap:BO-10] [cap:CMD-BOARD-INSERT-PICTURE] [cap:CMD-BOARD-RESIZE-PICTURE] [cap:CMD-BOARD-DRAW-STROKE] [cap:CMD-BOARD-SET-INK-POINT]', async () => {
  const http = await exercise(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await exercise(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120_000)
