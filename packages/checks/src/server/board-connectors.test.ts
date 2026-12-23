import { actionClient, isRefusal } from '@office/core'
import { faultsOfFile } from '@office/ooxml'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { layoutHost } from './board-layout-host.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

async function exercise(surface: 'sdk' | 'http' | 'mcp', via: Parameters<typeof layoutHost>[1]) {
  const host = await layoutHost(surface, via, ['connectFrames', 'reconnectFrames', 'lockFrame', 'moveFrame'])
  try {
    const box = { edit: 'addFrame', label: 'Start', x: 40, y: 40, width: 60, height: 40, clip: false }
    await host.seed([
      { ...box, label: 'Root', x: 0, y: 0, width: 500, height: 300 },
      { ...box },
      { ...box, x: 320, label: 'End' },
      { ...box, x: 235, y: 185, label: 'Other' },
    ])
    const [root, a, b, c] = z
      .tuple([z.string(), z.string(), z.string(), z.string()])
      .parse((await host.inspect()).objects?.map((o) => o.id))
    await host.seed([a, b, c].map((id) => ({ edit: 'reparentFrame', id, parent: root })))
    const connect = {
      edit: 'connectFrames',
      label: 'Review',
      from: { id: a, side: 'right' },
      to: { id: b, side: 'left' },
    }
    const remove = await host.apply(connect, { ...connect, to: connect.from }, 3)
    const added = (await host.inspect()).objects?.find((o) => o.kind === 'connector')
    const id = z.string().parse(added?.id)
    host.record(
      'connectFrames bounded list',
      ['Review', true, true, true],
      [added?.text, added?.edge?.from.id === a, added?.edge?.to.id === b, added?.edge?.route === undefined],
    )
    host.record('connectFrames private read', 'not_found', await host.outsideRead(id))
    const details = async () => {
      const edge = (await host.mediaAt(id)).objects?.[0]
      return [
        edge?.id === id,
        edge?.text,
        edge?.edge?.from.id === a,
        edge?.edge?.to.id === b,
        edge?.edge?.to.id === c,
        edge?.edge?.route?.points.at(0),
        edge?.edge?.route?.points.at(-1),
      ]
    }
    const before = [true, 'Review', true, true, false, { x: 100, y: 60 }, { x: 320, y: 60 }]
    const after = [true, 'Review', true, false, true, { x: 100, y: 60 }, { x: 235, y: 205 }]
    host.record('connectFrames route', before, await details())
    const reconnect = { edit: 'reconnectFrames', id, from: connect.from, to: { id: c, side: 'left' } }
    const failure = await host.attempt({ edit: 'lockFrame', id: b, locked: true }, reconnect)
    host.record('reconnectFrames original locked', 'locked', isRefusal(failure) ? failure.refused : 'changed')
    const restore = await host.apply(reconnect, { ...reconnect, to: { id: c, side: 'absent' } }, 4)
    host.record('reconnectFrames route', after, await details())
    await host.restart()
    host.record('reconnectFrames after restart', after, await details())
    const { bytes, warnings } = await host.exportMedia('board.pptx:1:' + root)
    host.record(
      'reconnectFrames PowerPoint notice',
      [0, true],
      [faultsOfFile(bytes).length, warnings.some((w) => w.includes('Board connectors'))],
    )
    await restore()
    host.record('reconnectFrames original endpoints', before, await details())
    await remove()
    host.record(
      'connectFrames removed',
      [4, false],
      [(await host.inspect()).objects?.length, (await host.inspect()).objects?.some((o) => o.kind === 'connector')],
    )
    return host.finish('BO12_OBSERVATIONS')
  } finally {
    await host.close()
  }
}
it('T13 A01 connects and reconnects Board ports across restart through the installed client [cap:BO-12] [cap:CMD-BOARD-CONNECT-FRAMES] [cap:CMD-BOARD-RECONNECT-FRAMES]', async () => {
  await withInstalledClient(async (connect) => expect(await exercise('sdk', () => connect)).toHaveLength(23))
}, 120000)
it('T16 A01 connects and reconnects Board ports across restart through HTTP and MCP [cap:BO-12] [cap:CMD-BOARD-CONNECT-FRAMES] [cap:CMD-BOARD-RECONNECT-FRAMES]', async () => {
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
