import { actionClient } from '@office/core'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { layoutHost } from './board-layout-host.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

async function exercise(surface: 'sdk' | 'http' | 'mcp', via: Parameters<typeof layoutHost>[1]) {
  const host = await layoutHost(surface, via, ['styleFrame', 'arrangeFrames'])
  try {
    const item = { edit: 'addFrame', x: 0, y: 0, width: 20, height: 20, label: 'Group', clip: false }
    await host.seed([
      item,
      { ...item, x: 10, width: 10, height: 50, label: 'Turn' },
      { ...item, x: 100, y: 120, label: 'Destination' },
    ])
    const [a, b, c] = z
      .tuple([z.string(), z.string(), z.string()])
      .parse((await host.inspect()).objects?.map((item) => item.id))
    await host.seed([{ edit: 'reparentFrame', id: b, parent: a }])
    const style = {
      preset: 'rect',
      fill: '#4477aa',
      colour: '#ffffff',
      degrees: 90,
      bold: true,
      italic: false,
      size: 14,
    }
    const request = { edit: 'styleFrame', id: b, ...style }
    const unstyle = await host.apply(request, { ...request, degrees: 361 }, 3)
    const inspect = async () => {
      const result = await host.inspect(),
        objects = result.objects ?? []
      expect(objects.map((item) => item.id)).toEqual([a, b, c])
      return [
        result.revision,
        objects.map(({ frame }) => [
          frame?.x,
          frame?.local?.x,
          frame?.parent === a,
          frame?.paint?.left,
          frame?.paint?.right,
        ]),
        objects[1]?.frame?.style ?? null,
      ]
    }
    const styled = [
      [0, 0, false, 0, 20],
      [10, 10, true, -10, 40],
      [100, 100, false, 100, 120],
    ]
    const aligned = [
      [80, 80, false, 80, 100],
      [90, 10, true, 70, 120],
      [100, 100, false, 100, 120],
    ]
    host.record('styleFrame appearance', [3, styled, style], await inspect())
    const align = { edit: 'arrangeFrames', ids: [a, c], axis: 'x', mode: 'end' }
    const restore = await host.apply(align, { ...align, ids: [a, b] }, 4)
    host.record('arrangeFrames end', [4, aligned, style], await inspect())
    await host.restart()
    host.record('arrangeFrames restart', [4, aligned, style], await inspect())
    await restore()
    host.record('arrangeFrames reversed', [5, styled, style], await inspect())
    await unstyle()
    host.record(
      'styleFrame original',
      [
        6,
        [
          [0, 0, false, 0, 20],
          [10, 10, true, 10, 20],
          [100, 100, false, 100, 120],
        ],
        null,
      ],
      await inspect(),
    )
    return host.finish('BO04_OBSERVATIONS')
  } finally {
    await host.close()
  }
}

it('T13 A02 arranges a rotated Board group across restart through the installed client [cap:BO-04] [cap:CMD-BOARD-ARRANGE-FRAMES] [cap:CMD-BOARD-STYLE-FRAME]', async () => {
  await withInstalledClient(async (connect) => expect(await exercise('sdk', () => connect)).toHaveLength(19))
}, 120_000)
it('T16 A02 arranges a rotated Board group across restart through HTTP and MCP [cap:BO-04] [cap:CMD-BOARD-ARRANGE-FRAMES] [cap:CMD-BOARD-STYLE-FRAME]', async () => {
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
