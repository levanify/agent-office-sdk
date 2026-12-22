import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { agentOf, idIn, joins } from '../server/test-office.ts'
import { overMcp } from '../server/over-mcp.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const snapshot = z.object({
  revision: z.int(),
  objects: z.array(
    z.object({
      id: z.string(),
      frame: z.object({
        x: z.number(),
        width: z.number(),
        parent: z.string().nullable(),
        local: z.object({ x: z.number() }),
      }),
    }),
  ),
})
async function setup(layout: boolean) {
  const current = await ownList()
  const names = [
    'addFrame',
    'reparentFrame',
    'moveFrame',
    'renameFrame',
    'lockFrame',
    ...(layout ? ['resizeLane'] : []),
  ]
  const edits = Object.fromEntries(names.map((name) => ['edit board ' + name, '2026-12-21']))
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const api = overMcp(await agentOf(boss), site.address)
    const id = idIn(await api.do('create', { type: 'board', title: 'Team lanes', in: shared }))
    const root = { edit: 'addFrame', label: 'Plan', clip: true, x: 0, y: 0, width: 140, height: 140 }
    await api.edit(id, [
      root,
      { ...root, x: 140, label: 'Build' },
      { ...root, x: 150, y: 20, width: 70, height: 40, label: 'Card' },
    ])
    const read = async () => snapshot.parse(await api.read(id, { what: 'object' }))
    const [a, b, child] = (await read()).objects
    if (!a || !b || !child) throw Error('Missing lanes')
    await api.edit(id, [{ edit: 'reparentFrame', id: child.id, parent: b.id }])
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + a.id, { width: 1440, height: 900 })
    await page.getByRole('region', { name: 'Board canvas' }).waitFor()
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('Card').waitFor()
    return { site, team, page, button, api, id, a, b, child, read, problems }
  } catch (error) {
    await site.close()
    throw error
  }
}

it('U02 T13 changes an announced Board divider around a card and reverses one edit [cap:BO-03] [cap:CMD-BOARD-RESIZE-LANE]', async () => {
  const { site, team, page, button, api, id, a, b, child, read, problems } = await setup(true)
  try {
    expect(await button('Resize lanes').count()).toBe(1)
    const input = page.getByLabel('First lane size', { exact: true })
    const before = await read(),
      initial = await button('Card').boundingBox()
    if (!initial) throw Error('Missing card geometry')
    expect(await input.inputValue()).toBe('140')
    await page.getByLabel('Lane minimum', { exact: true }).fill('60')
    await input.fill('210')
    await button('Resize lanes').click()
    await page.locator('.ao-board').getByRole('alert').waitFor()
    expect(await read()).toEqual(before)
    await input.fill('180')
    await button('Resize lanes').click()
    const resized = {
      revision: 3,
      objects: [
        { id: a.id, frame: { x: 0, width: 180, parent: null, local: { x: 0 } } },
        { id: b.id, frame: { x: 180, width: 100, parent: null, local: { x: 180 } } },
        { id: child.id, frame: { x: 190, width: 70, parent: b.id, local: { x: 10 } } },
      ],
    }
    await until(read, resized)
    await until(() => button('Card').boundingBox(), { ...initial, x: initial.x + 40 })
    await button('Undo').click()
    await until(read, { ...before, revision: 4 })
    await until(() => button('Card').boundingBox(), initial)
    await button('Redo').click()
    await until(read, { ...resized, revision: 5 })
    await page.reload()
    await button('Card').waitFor()
    await until(() => input.inputValue(), '180')
    await input.fill('160')
    await api.edit(id, [{ edit: 'renameFrame', id: child.id, label: 'Remote' }])
    await button('Remote').waitFor()
    await button('Resize lanes').click()
    await page.locator('.ao-board').getByRole('alert').waitFor()
    expect(await read()).toEqual({ ...resized, revision: 6 })
    const viewer = await joins(site.office, team, 'lanereader', 'viewer')
    const other = await site.as(viewer, '/files/' + id + '?place=' + a.id)
    await other.page.getByRole('button', { name: 'Remote', exact: true }).waitFor()
    expect(await other.page.getByRole('button', { name: 'Resize lanes' }).count()).toBe(0)
    await api.edit(id, [{ edit: 'lockFrame', id: b.id, locked: true }])
    await until(() => button('Resize lanes').count(), 0)
    expect([...problems, ...other.problems].filter((p) => !p.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)

it('U02 T13 keeps unannounced lane edits out of the Board editor and refuses a direct request [cap:BO-03] [cap:CMD-BOARD-RESIZE-LANE]', async () => {
  const { site, button, api, id, a, b, read } = await setup(false)
  try {
    const before = await read()
    expect(await button('Resize lanes').count()).toBe(0)
    expect(await api.send('fetch', { id, what: 'capabilities', place: 'board.resizeLane' })).toHaveProperty(
      'refused',
      'invalid',
    )
    const resize = { edit: 'resizeLane', lanes: [a.id, b.id], axis: 'x', index: 0, size: 180, minimum: 60 }
    expect(await api.tryEdit(id, [resize])).toHaveProperty('refused', 'invalid')
    expect(await read()).toEqual(before)
  } finally {
    await site.close()
  }
}, 120_000)
