import { actionClient } from '@office/core'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { layoutHost } from './board-layout-host.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

async function exercise(surface: 'sdk' | 'http' | 'mcp', via: Parameters<typeof layoutHost>[1]) {
  const host = await layoutHost(surface, via, ['stackFrame', 'hideFrame'])
  try {
    const base = { edit: 'addFrame', x: 0, y: 0, width: 200, height: 100, label: 'Base', clip: true }
    await host.seed([
      base,
      { ...base, label: 'Group' },
      { ...base, x: 20, y: 30, width: 80, height: 50, label: 'Member' },
    ])
    const [a, b, c] = z
      .tuple([z.string(), z.string(), z.string()])
      .parse((await host.inspect()).objects?.map((item) => item.id))
    await host.seed([{ edit: 'reparentFrame', id: c, parent: b }])
    const view = async () => {
      const file = await host.inspect()
      return [
        file.revision,
        file.objects?.map((o) => [
          o.id === a ? 'base' : o.id === b ? 'group' : o.id === c ? 'member' : 'unknown',
          o.frame?.hidden ?? false,
          o.frame?.parent === b,
        ]),
      ]
    }
    const start = ['base', false, false],
      group = ['group', false, false],
      member = ['member', false, true]
    host.record('before', [2, [start, group, member]], await view())
    const stack = { edit: 'stackFrame', id: b, relativeTo: a, position: 'below' }
    const restack = await host.apply(stack, { ...stack, relativeTo: c }, 3)
    host.record('group below', [3, [group, member, start]], await view())
    const hide = { edit: 'hideFrame', id: b, hidden: true }
    const show = await host.apply(hide, { ...hide, hidden: 'yes' }, 4)
    const hidden = [4, [['group', true, false], member, start]]
    host.record('presentation visibility', hidden, await view())
    await host.restart()
    host.record('restart', hidden, await view())
    await show()
    host.record('visible again', [5, [group, member, start]], await view())
    await restack()
    host.record('order restored', [6, [start, group, member]], await view())
    return host.finish('BO05_OBSERVATIONS')
  } finally {
    await host.close()
  }
}
it('T13 A02 reorders and hides Board groups through the installed client across restart [cap:BO-05] [cap:CMD-BOARD-STACK-FRAME] [cap:CMD-BOARD-HIDE-FRAME]', async () => {
  await withInstalledClient(async (connect) => expect(await exercise('sdk', () => connect)).toHaveLength(20))
}, 120_000)
it('T16 A02 reorders and hides Board groups through HTTP and MCP across restart [cap:BO-05] [cap:CMD-BOARD-STACK-FRAME] [cap:CMD-BOARD-HIDE-FRAME]', async () => {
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
