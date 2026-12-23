import { actionClient, isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { layoutHost } from './board-layout-host.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

async function exercise(surface: 'sdk' | 'http' | 'mcp', via: Parameters<typeof layoutHost>[1]) {
  const host = await layoutHost(surface, via, ['styleFrame', 'lockFrame'])
  try {
    const actor = await host.actorId()
    const frame = {
      edit: 'addFrame',
      x: 0,
      y: 0,
      width: 240,
      height: 160,
      clip: true,
      label: 'A proposal\nLonger text',
    }
    await host.seed([frame, { ...frame, x: 310, label: 'Review' }])
    const [a, b] = z.tuple([z.string(), z.string()]).parse((await host.inspect()).objects?.map((o) => o.id))
    const style = {
      edit: 'styleFrame',
      id: a,
      preset: 'note',
      fill: '#ffdd77',
      size: 16,
      colour: '#115577',
      bold: false,
      italic: false,
    }
    const claim = { ...style, note: { width: 110, height: 170, owner: 'self' } }
    const other = { ...style, id: b, bold: true }
    const inspect = async () =>
      (await host.inspect()).objects?.map(({ text, frame }) => [
        text,
        frame?.width,
        frame?.height,
        frame?.style?.fill,
        frame?.style?.bold,
        frame?.noteOwner === actor,
      ])
    const original = [
      ['A proposal\nLonger text', 110, 170, '#ffdd77', false, true],
      ['Review', 240, 160, '#ffdd77', true, false],
    ]
    const undo = await host.apply(claim, { ...claim, note: { width: 0, height: 10 } }, 2, other)
    host.record('styleFrame author and dimensions', original, await inspect())
    host.record('styleFrame private note', 'not_found', await host.outsideRead(a))
    const denied = await host.secondAttempt(
      { ...other, fill: '#aabbcc' },
      { ...claim, note: { ...claim.note, owner: 'clear' } },
    )
    host.record('styleFrame protected release', 'locked', isRefusal(denied) ? denied.refused : 'changed')
    const take = await host.secondAttempt(claim)
    host.record('styleFrame protected claim', 'locked', isRefusal(take) ? take.refused : 'changed')
    const locked = await host.attempt({ edit: 'lockFrame', id: a, locked: true }, claim)
    host.record('styleFrame locked resize', 'locked', isRefusal(locked) ? locked.refused : 'changed')
    const wrong = await host.attempt({ ...claim, note: { ...claim.note, owner: actor } })
    host.record('styleFrame no supplied identity', 'invalid', isRefusal(wrong) ? wrong.refused : 'changed')
    host.record('styleFrame rollback', original, await inspect())
    await host.restart()
    host.record('styleFrame reopened notes', original, await inspect())
    await undo()
    host.record(
      'styleFrame reset',
      [
        [240, 160, true, true],
        [240, 160, true, true],
      ],
      (await host.inspect()).objects?.map(({ frame }) => [
        frame?.width,
        frame?.height,
        frame?.style === undefined,
        frame?.noteOwner === undefined,
      ]),
    )
    return host.finish('BO13_OBSERVATIONS')
  } finally {
    await host.close()
  }
}
it('T13 A02 resizes and recolors notes in one request through the installed client and rechecks actor identity after restart [cap:BO-13]', async () => {
  await withInstalledClient(async (connect) => expect(await exercise('sdk', () => connect)).toHaveLength(16))
}, 120000)
it('T16 A02 resizes and recolors notes through HTTP and MCP with protected attribution and undo [cap:BO-13]', async () => {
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
