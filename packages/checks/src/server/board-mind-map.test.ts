import { boardFrames } from '@office/server'
import { shelfContext } from '@office/draw'
import { actionClient, isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { layoutHost } from './board-layout-host.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

async function exercise(surface: 'sdk' | 'http' | 'mcp', via: Parameters<typeof layoutHost>[1]) {
  const host = await layoutHost(surface, via, ['addBranch', 'moveBranch', 'lockFrame'])
  try {
    await host.seed([{ edit: 'addFrame', x: 0, y: 0, width: 160, height: 60, label: 'Plan', clip: false }])
    const id = z.string().parse((await host.inspect()).objects?.[0]?.id)
    const add = { edit: 'addBranch', id, parent: null, position: 0, label: 'Review' }
    await host.seed([add, { ...add, label: 'Approve', position: 1 }])
    const read = async () => (await host.mediaAt(id)).objects?.[0]?.frame?.mindMap?.nodes ?? []
    const [a, b] = z.tuple([z.string(), z.string()]).parse((await read()).map((n) => n.id))
    const child = { ...add, parent: a, label: 'Totals' }
    const remove = await host.apply(child, { ...child, position: 4 }, 3)
    const c = z.string().parse((await read())[1]?.id)
    const identity = (key: string | null) =>
      key === a ? 'A' : key === b ? 'B' : key === c ? 'C' : key === null ? 'root' : 'unknown'
    const inspect = async () =>
      (await read()).map((node) => [identity(node.id), identity(node.parent), node.label, node.x, node.y])
    const prior = [
      ['A', 'root', 'Review', 320, 30],
      ['C', 'A', 'Totals', 560, 30],
      ['B', 'root', 'Approve', 320, 110],
    ]
    const moved = [
      ['B', 'root', 'Approve', 320, 30],
      ['A', 'B', 'Review', 560, 30],
      ['C', 'A', 'Totals', 800, 30],
    ]
    host.record('addBranch positions', prior, await inspect())
    host.record('addBranch summary', { count: 3 }, (await host.inspect()).objects?.[0]?.frame?.mindMap)
    host.record('addBranch private map', 'not_found', await host.outsideRead(id))
    const lock = await host.attempt({ edit: 'lockFrame', id, locked: true }, child)
    host.record('addBranch locked map', 'locked', isRefusal(lock) ? lock.refused : 'saved')
    const move = { edit: 'moveBranch', id, parent: b, position: 0, branch: a }
    const restore = await host.apply(move, { ...move, parent: c }, 4)
    host.record('moveBranch subtree', moved, await inspect())
    const rollback = await host.attempt({ ...child, label: 'Bad' }, { ...move, branch: b, parent: c })
    host.record('moveBranch cyclic rollback', 'invalid', isRefusal(rollback) ? rollback.refused : 'saved')
    await host.restart()
    host.record('moveBranch reopen', moved, await inspect())
    const result = await host.exportMedia('board.pptx:1:' + id)
    host.record(
      'moveBranch export notice',
      true,
      result.warnings.some((message) => message.includes('mind map')),
    )
    await restore()
    host.record('moveBranch restore', prior, await inspect())
    await remove()
    host.record('addBranch restore', [prior[0], prior[2]], await inspect())
    return host.finish('BO14_OBSERVATIONS')
  } finally {
    await host.close()
  }
}
it('T13 A02 adds and reparents a mind map subtree through the installed client after guarded branch reads [cap:BO-14] [cap:CMD-BOARD-ADD-BRANCH] [cap:CMD-BOARD-MOVE-BRANCH]', async () => {
  await withInstalledClient(async (connect) => expect(await exercise('sdk', () => connect)).toHaveLength(24))
}, 120000)
it('T16 A02 adds and reparents a mind map subtree through HTTP and MCP and verifies undo after restart [cap:BO-14] [cap:CMD-BOARD-ADD-BRANCH] [cap:CMD-BOARD-MOVE-BRANCH]', async () => {
  const http = await exercise(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await exercise(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120000)

it('A09 restores a thousand ordered levels in a Board map and refuses overflow without dropping any branch [cap:BO-14]', () => {
  const provider = boardFrames({ layout: true, allow: (name) => name === 'addBranch' })
  const branches = Array.from({ length: 1000 }, (_, i) => ({
    id: 'n_' + i,
    parent: i === 0 ? null : 'n_' + (i - 1),
    label: 'Step ' + i,
  }))
  const frame = {
    id: 'b_1',
    parent: null,
    locked: false,
    label: 'Root',
    clip: false,
    x: 0,
    y: 0,
    width: 120,
    height: 80,
  }
  const source = (items: typeof branches) =>
    new TextEncoder().encode(JSON.stringify({ version: 1, title: 'Deep', frames: [{ ...frame, branches: items }] }))
  const file = provider.open(source(branches)),
    before = file.save()
  const read = file.read({ what: 'object', place: frame.id, after: undefined, limit: 1, role: 'viewer' })
  if (isRefusal(read)) throw Error(read.message)
  const map = read.objects?.[0]?.frame?.mindMap
  expect(map?.count).toBe(1000)
  expect(map?.nodes?.at(-1)).toMatchObject({ id: 'n_999', x: 240060, y: 40 })
  const context = shelfContext()
  const extra = { edit: 'addBranch', id: frame.id, parent: 'n_999', position: 0, label: 'Overflow' }
  expect(file.request([extra], context, { now: context.now, fresh: 'no' })).toHaveProperty('refusal')
  expect(file.save()).toEqual(before)
  expect(() => provider.open(source([...branches, { id: 'n_more', parent: null, label: 'Extra' }]))).toThrow()
  expect(() =>
    provider.open(
      source([
        { id: 'n_a', parent: null, label: 'First' },
        { id: 'n_a', parent: null, label: 'Second' },
      ]),
    ),
  ).toThrow()
})
