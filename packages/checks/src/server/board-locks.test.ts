import { actionClient, isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { layoutHost } from './board-layout-host.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

async function exercise(surface: 'sdk' | 'http' | 'mcp', via: Parameters<typeof layoutHost>[1]) {
  const host = await layoutHost(surface, via, ['lockFrame', 'moveFrame', 'renameFrame'])
  try {
    const root = { edit: 'addFrame', x: 0, y: 0, width: 300, height: 220, label: 'Root', clip: true }
    await host.seed([
      root,
      { ...root, x: 40, y: 40, width: 100, height: 60, label: 'Member' },
      { ...root, x: 400, label: 'Next' },
    ])
    const [a, b, c] = z
      .tuple([z.string(), z.string(), z.string()])
      .parse((await host.inspect()).objects?.map((item) => item.id))
    await host.seed([{ edit: 'reparentFrame', id: b, parent: a }])
    const read = async () => {
      const current = await host.inspect()
      return [
        current.revision,
        current.objects?.map((obj) => [obj.text, obj.frame?.locked, obj.frame?.x, obj.frame?.parent === a]),
      ]
    }
    const state = (revision: number, group: boolean, member: boolean, x = 40) => [
      revision,
      [
        ['Root', group, 0, false],
        ['Member', member, x, true],
        ['Next', false, 400, false],
      ],
    ]
    const lock = { edit: 'lockFrame', id: a, locked: true }
    const direct = { ...lock, id: b },
      unlock = { ...lock, locked: false }
    const move = { edit: 'moveFrame', id: b, x: 80, y: 40 }
    const check = async (operation: string, want: string, ...batch: Parameters<typeof host.attempt>) => {
      const result = await host.attempt(...batch)
      host.record(operation, want, isRefusal(result) ? result.refused : 'saved')
    }
    host.record('start', state(2, false, false), await read())
    const undo = await host.apply(lock, { ...lock, locked: 'yes' }, 3)
    await host.restart()
    host.record('persisted lock', state(3, true, false), await read())
    await check('root move', 'locked', { ...move, id: a })
    await check('batch rollback', 'locked', { edit: 'renameFrame', id: c, label: 'Wrong' }, move)
    await check('attach to descendant', 'locked', { edit: 'reparentFrame', id: c, parent: b })
    await check('unlock under ancestor', 'locked', { ...direct, locked: false })
    await check('unknown frame', 'deleted', { ...direct, id: 'b_missing' })
    host.record('unchanged', state(3, true, false), await read())
    await undo()
    host.record('undo root', state(4, false, false), await read())
    await check('nested locks', 'saved', direct, lock)
    await check('explicit group unlock', 'saved', unlock)
    host.record('independent locks', state(6, false, true), await read())
    await check('member still locked', 'locked', move)
    await check('explicit member unlock and move', 'saved', { ...direct, locked: false }, move)
    host.record('released', state(7, false, false, 80), await read())
    return host.finish('BO06_OBSERVATIONS')
  } finally {
    await host.close()
  }
}
it('T13 A09 locks a Board subtree, restarts and explicitly unlocks through the installed client [cap:BO-06] [cap:CMD-BOARD-LOCK-FRAME]', async () => {
  await withInstalledClient(async (connect) => expect(await exercise('sdk', () => connect)).toHaveLength(22))
}, 120000)
it('T13 A09 locks a Board subtree, restarts and explicitly unlocks over HTTP and MCP [cap:BO-06] [cap:CMD-BOARD-LOCK-FRAME]', async () => {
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
