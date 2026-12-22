import { Buffer } from 'node:buffer'
import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, joins, listIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('U02 A02 uploads a Board picture, resizes proportionally and draws one undoable stroke with an editable sample [cap:BO-09] [cap:BO-10]', async () => {
  const current = await ownList()
  const announced = Object.fromEntries(
    ['addFrame', 'moveFrame', 'insertPicture', 'resizePicture', 'drawStroke', 'setInkPoint'].map((name) => [
      'edit board ' + name,
      '2026-12-21',
    ]),
  )
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...announced } },
  })
  try {
    const team = await site.found()
    const { boss, shared } = team
    const viewer = await joins(site.office, team, 'audience', 'viewer')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Sketch', in: shared }))
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1480, height: 995 })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const label = (name: string) => page.getByLabel(name, { exact: true })
    const items = async () =>
      listIn(
        await viewer.read(id, { what: 'object' }),
        'objects',
        z.object({ id: z.string(), frame: z.object({ width: z.number(), height: z.number() }) }),
      )
    const commit = (n: number) => until(async () => (await viewer.read(id))['revision'], n)
    await button('Add frame').waitFor()
    expect(await label('Insert picture').count()).toBe(1)
    const buffer = Buffer.alloc(62)
    buffer.set([66, 77, 62])
    buffer.set([54, 0, 0, 0, 40, 0, 0, 0, 2, 0, 0, 0, 1, 0, 0, 0, 1, 0, 24, 0], 10)
    buffer.set([0, 0, 255, 255, 0, 0], 54)
    await label('Insert picture').setInputFiles({ name: 'Badge.bmp', mimeType: 'image/bmp', buffer })
    await commit(1)
    const [picture] = await items()
    if (!picture) throw Error('Missing picture')
    await label('Choose a frame').selectOption(picture.id)
    const image = page.locator('.ao-board-frame img')
    await until(() => image.evaluate((element) => element instanceof HTMLImageElement && element.naturalWidth), 2)
    await label('Picture width').fill('240')
    await button('Resize picture').click()
    await commit(2)
    expect((await items())[0]?.frame).toEqual({ width: 240, height: 120 })
    const area = await image.boundingBox()
    if (!area) throw Error('Missing resized image')
    expect([area.width, area.height]).toEqual([240, 120])
    await button('Draw stroke').click()
    const box = await page.getByLabel('Board canvas').boundingBox()
    if (!box) throw Error('Missing Board')
    await page.mouse.move(box.x + 50, box.y + 50)
    await page.mouse.down()
    await page.mouse.move(box.x + 110, box.y + 110, { steps: 4 })
    await page.mouse.up()
    await commit(3)
    const [, ink] = await items()
    if (!ink) throw Error('Missing stroke')
    const marks = page.locator('.ao-board-frame path[stroke-linecap="round"]')
    expect(await marks.count()).toBeGreaterThan(0)
    await button('Undo').click()
    await commit(4)
    expect(await items()).toHaveLength(1)
    await button('Redo').click()
    await commit(5)
    await label('Choose a frame').selectOption(ink.id)
    await label('Sample pressure').fill('0.8')
    await button('Update sample').click()
    await commit(6)
    const first = async () =>
      listIn(
        await viewer.read(id, { what: 'object', place: ink.id }),
        'objects',
        z.object({ frame: z.object({ ink: z.object({ samples: z.array(z.object({ pressure: z.number() })) }) }) }),
      )[0]?.frame.ink.samples[0]?.pressure
    expect(await first()).toBe(0.8)
    await page.reload()
    await image.waitFor()
    expect(await marks.count()).toBeGreaterThan(0)
    const second = await site.as(viewer, '/files/' + id + '?place=' + picture.id)
    await second.page.locator('.ao-board-frame img').waitFor()
    expect(await second.page.getByLabel('Insert picture').count()).toBe(0)
    for (const name of ['Resize picture', 'Draw stroke', 'Update sample'])
      expect(await second.page.getByRole('button', { name, exact: true }).count()).toBe(0)
    expect([...problems, ...second.problems].filter((error) => !error.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
