import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, joins } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const data = z.object({
  revision: z.int(),
  objects: z.array(
    z.object({
      id: z.string(),
      text: z.string(),
      frame: z.object({ parent: z.string().nullable(), x: z.number(), y: z.number() }),
    }),
  ),
})

it('U01 U02 adds, labels, attaches and detaches a clipped Board child with reversible controls [cap:BO-02] [cap:CMD-BOARD-ADD-FRAME] [cap:CMD-BOARD-RENAME-FRAME] [cap:CMD-BOARD-REPARENT-FRAME]', async () => {
  const current = await ownList()
  const names = ['addFrame', 'lockFrame', 'moveFrame', 'renameFrame', 'reparentFrame']
  const edits = Object.fromEntries(names.map((name) => ['edit board ' + name, '2026-12-21']))
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const reader = await joins(site.office, team, 'observer', 'viewer')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Plan', in: shared }))
    const read = async () => data.parse(await reader.read(id, { what: 'object' }))
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const label = (name: string) => page.getByLabel(name, { exact: true })
    const revision = async (n: number) => {
      await until(async () => (await read()).revision, n)
      return (await read()).objects
    }
    await button('Add frame').click()
    const [root] = await revision(1)
    if (!root) throw Error('Empty Board')
    expect(root.frame).toEqual({ x: -120, y: -70, parent: null })
    await button('Add frame').click()
    const pair = await revision(2)
    expect(pair.map((row) => row.text)).toEqual(['Frame 1', 'Frame 2'])
    await button('Undo').click()
    expect(await revision(3)).toEqual([root])
    await button('Redo').click()
    expect(await revision(4)).toEqual(pair)
    const child = pair[1]
    if (!child) throw Error('Missing second frame')
    await label('Choose a frame').selectOption(child.id)
    await label('Frame label').fill('Milestone')
    await button('Apply frame').click()
    expect(await revision(5)).toEqual([root, { ...child, text: 'Milestone' }])
    await button('Undo').click()
    expect(await revision(6)).toEqual(pair)
    await button('Redo').click()
    expect(await revision(7)).toEqual([root, { ...child, text: 'Milestone' }])
    await label('Frame X').fill('80')
    await button('Apply frame').click()
    const free = { id: child.id, text: 'Milestone', frame: { x: 80, y: -70, parent: null } }
    expect(await revision(8)).toEqual([root, free])
    const attached = { ...free, frame: { ...free.frame, parent: root.id } }
    await label('Parent frame').selectOption(root.id)
    expect(await revision(9)).toEqual([root, attached])
    const width = async () => (await button('Milestone').boundingBox())?.width
    await until(width, 40)
    await button('Undo').click()
    expect(await revision(10)).toEqual([root, free])
    await until(width, 240)
    await button('Redo').click()
    expect(await revision(11)).toEqual([root, attached])
    await until(width, 40)
    await label('Parent frame').selectOption('')
    expect(await revision(12)).toEqual([root, free])
    await page.reload()
    await button('Milestone').waitFor()
    await until(width, 240)
    expect((await read()).objects).toEqual([root, free])
    const viewer = await site.as(reader, '/files/' + id + '?place=' + child.id)
    const panel = viewer.page.getByRole('form', { name: 'Frame properties' })
    await panel.waitFor()
    for (const name of ['Frame label', 'Parent frame'])
      expect(await panel.getByLabel(name, { exact: true }).isDisabled()).toBe(true)
    expect(await viewer.page.getByRole('button', { name: 'Add frame', exact: true }).count()).toBe(0)
    expect([...problems, ...viewer.problems].filter((error) => !error.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
