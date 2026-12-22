import { actionClient } from '@office/core'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { good } from './test-office.ts'
import { layoutHost } from './board-layout-host.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

async function exercise(surface: 'sdk' | 'http' | 'mcp', via: Parameters<typeof layoutHost>[1]) {
  const host = await layoutHost(surface, via, ['styleFrame', 'renameFrame', 'lockFrame'])
  try {
    const top = { edit: 'addFrame', x: 40, y: 60, width: 240, height: 180, label: 'Plan', clip: true }
    await host.seed([top])
    const id = z.string().parse((await host.inspect()).objects?.[0]?.id)
    const style = {
      preset: 'diamond',
      fill: '#ffffff',
      colour: '#214263',
      size: 18,
      bold: true,
      italic: true,
      degrees: 0,
    }
    const apply = { edit: 'styleFrame', id, ...style }
    const revert = await host.apply(apply, { ...apply, size: 0 }, 2)
    const refused = z.object({ refused: z.string() })
    const describe = async () => {
      const info = await host.inspect()
      const [item] = info.objects ?? []
      return [info.revision, item?.id === id, item?.text, item?.frame?.style ?? null]
    }
    host.record('measured label style', [2, true, 'Plan', style], await describe())
    host.record(
      'reject bad preset',
      'invalid',
      refused.parse(await host.attempt({ ...apply, preset: 'triangle' })).refused,
    )
    host.record(
      'reject malformed color',
      'invalid',
      refused.parse(await host.attempt({ ...apply, colour: 'black' })).refused,
    )
    const rename = { edit: 'renameFrame', id, label: 'Goals < now & later' }
    const restore = await host.apply(rename, { ...rename, id: 'wrong' }, 3)
    host.record('rename preserves typography', [3, true, rename.label, style], await describe())
    await host.restart()
    host.record('saved typography', [3, true, rename.label, style], await describe())
    await restore()
    host.record('undo only name', [4, true, 'Plan', style], await describe())
    await revert()
    host.record('restore original shape', [5, true, 'Plan', null], await describe())
    good(await host.attempt({ edit: 'lockFrame', id, locked: true }))
    host.record('style blocked by lock', 'locked', refused.parse(await host.attempt(apply)).refused)
    host.record('rename blocked by lock', 'locked', refused.parse(await host.attempt(rename)).refused)
    host.record('failed edits unchanged', [6, true, 'Plan', null], await describe())
    return host.finish('BO08_OBSERVATIONS')
  } finally {
    await host.close()
  }
}

it('T13 A02 styles and renames a Board diamond across restart through the installed client [cap:BO-08] [cap:BO-11]', async () => {
  await withInstalledClient(async (connect) => expect(await exercise('sdk', () => connect)).toHaveLength(24))
}, 120_000)
it('T16 A02 styles and renames a Board diamond across restart through HTTP and MCP [cap:BO-08] [cap:BO-11]', async () => {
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
