import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, listIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('U02 previews the rotated face and clip together while dragging a Board group [cap:BO-04] [cap:CMD-BOARD-STYLE-FRAME]', async () => {
  const current = await ownList()
  const edits = Object.fromEntries(
    ['addFrame', 'moveFrame', 'reparentFrame', 'styleFrame'].map((name) => ['edit board ' + name, '2026-12-21']),
  )
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'board', title: 'Drag', in: shared }))
    const root = { edit: 'addFrame', x: 0, y: 0, width: 200, height: 120, label: 'Container', clip: true }
    await boss.edit(id, [root, { ...root, x: 80, y: 40, width: 80, height: 40, label: 'Face' }])
    const [first, second] = listIn(await boss.read(id, { what: 'object' }), 'objects', z.object({ id: z.string() }))
    if (!first || !second) throw Error('Missing parent and child')
    await boss.edit(id, [
      { edit: 'reparentFrame', id: second.id, parent: first.id },
      {
        edit: 'styleFrame',
        id: second.id,
        preset: 'rect',
        fill: '#336699',
        colour: '#ffffff',
        size: 12,
        bold: false,
        italic: false,
        degrees: 90,
      },
    ])
    const { page } = await site.as(boss, '/files/' + id + '?place=' + first.id, { width: 1440, height: 900 })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const face = button('Face'),
      container = button('Container')
    await face.waitFor()
    const before = await face.boundingBox(),
      start = await container.boundingBox()
    if (!before || !start) throw Error('Missing rendered faces')
    const x = Math.round(start.x) + 20,
      y = Math.round(start.y) + 20
    await page.mouse.move(x, y)
    await page.mouse.down()
    await page.mouse.move(x + 48, y + 16, { steps: 4 })
    await until(async () => (await container.boundingBox())?.x, start.x + 48)
    const currentFace = await face.boundingBox()
    expect([currentFace?.x === before.x + 48, currentFace?.y === before.y + 16]).toEqual([true, true])
    const revision = async () => (await boss.read(id))['revision']
    expect(await revision()).toBe(2)
    await page.mouse.up()
    await until(revision, 3)
    expect(await face.boundingBox()).toEqual(currentFace)
    await button('Undo').click()
    await until(revision, 4)
    await until(() => face.boundingBox(), before)
    expect(await button('Arrange').count()).toBe(0)
  } finally {
    await site.close()
  }
}, 120_000)
