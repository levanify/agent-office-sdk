import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const snapshot = z.object({
  revision: z.int(),
  objects: z.array(z.object({ id: z.string(), text: z.string(), frame: z.object({ x: z.number(), y: z.number() }) })),
})

it('U02 U03 captures a Board drag beyond the canvas and previews clipped descendants without edits [cap:BO-02] [cap:CMD-BOARD-MOVE-FRAME]', async () => {
  const current = await ownList()
  const names = ['addFrame', 'moveFrame', 'renameFrame', 'reparentFrame']
  const edits = Object.fromEntries(names.map((name) => ['edit board ' + name, '2026-12-21']))
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'board', title: 'Container', in: shared }))
    const root = { edit: 'addFrame', label: 'Root', x: 0, y: 0, width: 240, height: 120, clip: true }
    await boss.edit(id, [root, { ...root, x: 180, y: 35, width: 90, height: 60, label: 'Child' }])
    const inspect = async () => snapshot.parse(await boss.read(id, { what: 'object' }))
    const [parent, child] = (await inspect()).objects
    if (!parent || !child) throw Error('Missing test frames')
    await boss.edit(id, [{ edit: 'reparentFrame', id: child.id, parent: parent.id }])
    const before = await inspect()
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + parent.id, { width: 1440, height: 900 })
    const canvas = page.getByRole('region', { name: 'Board canvas' })
    const frame = (name: string) => canvas.getByRole('button', { name, exact: true })
    await frame('Child').waitFor()
    const region = await canvas.boundingBox(),
      first = await frame('Root').boundingBox(),
      second = await frame('Child').boundingBox()
    if (!region || !first || !second) throw Error('Missing canvas bounds')
    expect(second).toEqual({ x: first.x + 180, y: first.y + 35, width: 60, height: 60 })
    const x = Math.round(first.x) + 20,
      y = Math.round(first.y) + 70
    const start = async () => {
      await page.mouse.move(x, y)
      await page.mouse.down()
    }
    await start()
    await page.mouse.move(x + 32, y + 24, { steps: 4 })
    await until(async () => (await frame('Root').boundingBox())?.x, first.x + 32)
    expect(await frame('Child').boundingBox()).toEqual({ ...second, x: second.x + 32, y: second.y + 24 })
    expect(await page.getByLabel('Frame X', { exact: true }).inputValue()).toBe('0')
    expect(await inspect()).toEqual(before)
    const outside = Math.floor(region.y) - 8
    await page.mouse.move(x + 32, outside)
    await page.mouse.up()
    const dy = outside - y
    await until(inspect, {
      revision: 3,
      objects: [
        { ...parent, frame: { x: 32, y: dy } },
        { ...child, frame: { x: 212, y: 35 + dy } },
      ],
    })
    await page.getByRole('button', { name: 'Undo', exact: true }).click()
    await until(inspect, { ...before, revision: 4 })
    await until(() => frame('Child').boundingBox(), second)
    const cx = x + 180
    await page.mouse.move(cx, y)
    await page.mouse.down()
    await page.mouse.move(cx - 45, y)
    await until(() => frame('Child').boundingBox(), { ...second, x: second.x - 45, width: 90 })
    await canvas.dispatchEvent('pointercancel', { pointerId: 1, isPrimary: true })
    await page.mouse.up()
    await until(() => frame('Child').boundingBox(), second)
    await start()
    await page.mouse.up()
    expect(await inspect()).toEqual({ ...before, revision: 4 })
    await start()
    await page.mouse.move(x - 20, y)
    await boss.edit(id, [{ edit: 'renameFrame', id: child.id, label: 'Remote' }])
    await frame('Remote').waitFor()
    await page.mouse.up()
    await page.locator('.ao-board').getByRole('alert').waitFor()
    expect(await inspect()).toEqual({ revision: 5, objects: [parent, { ...child, text: 'Remote' }] })
    expect(problems.filter((problem) => !problem.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
