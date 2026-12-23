import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, joins } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const shape = z.object({
  id: z.string(),
  frame: z.object({
    x: z.number(),
    local: z.object({ x: z.number() }),
    parent: z.string().nullable(),
    style: z.object({ degrees: z.number(), fill: z.string() }).optional(),
  }),
})

it('U02 U03 turns a clipped member and aligns its group in the announced Board editor [cap:BO-04] [cap:CMD-BOARD-ARRANGE-FRAMES] [cap:CMD-BOARD-STYLE-FRAME]', async () => {
  const current = await ownList()
  const edits = Object.fromEntries(
    ['addFrame', 'reparentFrame', 'moveFrame', 'renameFrame', 'arrangeFrames', 'styleFrame'].map((name) => [
      'edit board ' + name,
      '2026-12-21',
    ]),
  )
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const team = await site.found()
    const { boss, shared } = team
    const viewer = await joins(site.office, team, 'design', 'viewer')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Rotated groups', in: shared }))
    const root = { edit: 'addFrame', x: 0, y: 0, width: 120, height: 110, label: 'Group', clip: true }
    await boss.edit(id, [
      root,
      { ...root, x: 40, y: 0, width: 100, height: 60, label: 'Turn' },
      { ...root, x: 200, y: 120, width: 100, height: 60, label: 'Destination' },
    ])
    const read = async () =>
      z.object({ revision: z.int(), objects: z.array(shape) }).parse(await viewer.read(id, { what: 'object' }))
    const [a, b, c] = (await read()).objects
    if (!a || !b || !c) throw Error('Missing initial objects')
    await boss.edit(id, [{ edit: 'reparentFrame', id: b.id, parent: a.id }])
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + b.id, { width: 1440, height: 900 })
    const hit = (name: string) => page.getByRole('button', { name, exact: true })
    const input = (name: string) => page.getByLabel(name, { exact: true })
    await hit('Turn').waitFor()
    expect(await hit('Style').count()).toBe(1)
    await hit('Style').click()
    await input('Frame rotation').fill('90')
    await input('Frame fill').fill('#4477aa')
    await hit('Apply style').click()
    await until(async () => (await read()).objects[1]?.frame.style, { degrees: 90, fill: '#4477aa' })
    const face = await hit('Turn').boundingBox(),
      base = await hit('Group').boundingBox()
    if (!face || !base) throw Error('Missing turned member')
    expect([face.width, face.height]).toEqual([60, 100])
    await page.mouse.click(base.x + 45, base.y + 20)
    await until(() => input('Choose a frame').inputValue(), a.id)
    await page.mouse.click(base.x + 85, base.y - 10)
    expect(await input('Choose a frame').inputValue()).toBe(a.id)
    await page.mouse.click(base.x + 85, base.y + 20)
    await until(() => input('Choose a frame').inputValue(), b.id)
    await input('Choose a frame').selectOption(a.id)
    const arrange = async () => {
      await hit('Arrange').click()
      await input('Arrange with').selectOption([c.id])
      await input('Arrange axis').selectOption('x')
      await input('Alignment').selectOption('end')
    }
    await arrange()
    await hit('Arrange frames').click()
    const positions = async () => {
      const next = await read()
      return [next.revision, ...next.objects.map((o) => o.frame.x)]
    }
    await until(positions, [4, 180, 220, 200])
    expect((await read()).objects[1]?.frame).toMatchObject({ parent: a.id, local: { x: 40 } })
    await hit('Undo').click()
    await until(positions, [5, 0, 40, 200])
    await hit('Redo').click()
    await until(positions, [6, 180, 220, 200])
    await page.reload()
    await hit('Group').waitFor()
    await input('Choose a frame').selectOption(a.id)
    await arrange()
    await boss.edit(id, [{ edit: 'renameFrame', id: c.id, label: 'Changed' }])
    await hit('Changed').waitFor()
    await hit('Arrange frames').click()
    await page.locator('.ao-board').getByRole('alert').waitFor()
    expect(await positions()).toEqual([7, 180, 220, 200])
    const other = await site.as(viewer, '/files/' + id + '?place=' + a.id)
    const member = other.page.getByRole('button', { name: 'Turn', exact: true })
    await member.waitFor()
    expect((await member.boundingBox())?.width).toBe(60)
    expect(await member.evaluate((e) => getComputedStyle(e).backgroundColor)).toBe('rgb(68, 119, 170)')
    for (const name of ['Arrange', 'Style'])
      expect(await other.page.getByRole('button', { name, exact: true }).count()).toBe(0)
    expect([...problems, ...other.problems].filter((p) => !p.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
