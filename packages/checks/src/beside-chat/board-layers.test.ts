import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, joins } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const snapshot = z.object({
  revision: z.int(),
  objects: z.array(z.object({ id: z.string(), text: z.string(), frame: z.object({ hidden: z.boolean().optional() }) })),
})

it('U02 U03 stacks a Board group by its visible hit and hides only its presentation subtree [cap:BO-05] [cap:CMD-BOARD-STACK-FRAME] [cap:CMD-BOARD-HIDE-FRAME]', async () => {
  const current = await ownList()
  const edits = Object.fromEntries(
    ['addFrame', 'moveFrame', 'reparentFrame', 'stackFrame', 'hideFrame', 'lockFrame'].map((name) => [
      'edit board ' + name,
      '2026-12-21',
    ]),
  )
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const id = idIn(await boss.do('create', { type: 'board', title: 'Overlaps', in: shared }))
    const root = { edit: 'addFrame', x: 0, y: 0, width: 240, height: 160, label: 'Base', clip: true }
    await boss.edit(id, [
      root,
      { ...root, label: 'Overlay' },
      { ...root, x: 40, y: 30, width: 100, height: 80, label: 'Inside' },
    ])
    const read = async () => snapshot.parse(await boss.read(id, { what: 'object' }))
    const [a, b, c] = (await read()).objects
    if (!a || !b || !c) throw Error('Missing overlapping group')
    await boss.edit(id, [{ edit: 'reparentFrame', id: c.id, parent: b.id }])
    const before = await read()
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + b.id, { width: 1440, height: 900 })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const choose = page.getByLabel('Choose a frame', { exact: true })
    const click = async (want: string) => {
      const bounds = await button('Inside').boundingBox()
      if (!bounds) throw Error('Missing child')
      await page.mouse.click(bounds.x + 20, bounds.y + 20)
      await until(() => choose.inputValue(), want)
    }
    await button('Inside').waitFor()
    await click(c.id)
    await choose.selectOption(b.id)
    await button('Layers').click()
    await page.getByLabel('Relative frame', { exact: true }).selectOption(a.id)
    await button('Move below').click()
    const after = { revision: 3, objects: [b, c, a] }
    await until(read, after)
    expect(await choose.inputValue()).toBe(b.id)
    await click(a.id)
    await button('Undo').click()
    await until(read, { ...before, revision: 4 })
    await click(c.id)
    await button('Redo').click()
    await until(read, { ...after, revision: 5 })
    await page.reload()
    await button('Inside').waitFor()
    await click(a.id)
    await choose.selectOption(b.id)
    await button('Layers').click()
    await button('Hide in presentation').click()
    await until(async () => (await read()).objects[0]?.frame.hidden, true)
    expect(await button('Inside').count()).toBe(1)
    await button('Presentation preview').click()
    expect(await button('Inside').count()).toBe(0)
    expect(await button('Overlay').count()).toBe(0)
    expect(await button('Base').count()).toBe(1)
    expect(await button('Layers').count()).toBe(0)
    await button('Exit preview').click()
    await button('Undo').click()
    await until(read, { ...after, revision: 7 })
    await button('Redo').click()
    await until(async () => (await read()).revision, 8)
    const viewer = await joins(site.office, team, 'layers', 'viewer')
    const other = await site.as(viewer, '/files/' + id)
    await other.page.getByRole('button', { name: 'Inside', exact: true }).waitFor()
    expect(await other.page.getByRole('button', { name: 'Layers', exact: true }).count()).toBe(0)
    await other.page.getByRole('button', { name: 'Presentation preview', exact: true }).click()
    expect(await other.page.getByRole('button', { name: 'Inside', exact: true }).count()).toBe(0)
    expect((await read()).revision).toBe(8)
    expect([...problems, ...other.problems].filter((p) => !p.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
