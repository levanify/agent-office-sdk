import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { joinedTypes } from '@office/server'
import type { DeckEdit } from '@office/deck'
import { expect, it } from 'vitest'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { withInstalledClient } from './installed-client.ts'

type Connection = (who: Caller) => OfficeActionClient
type Surface = 'sdk' | 'http' | 'mcp'
interface Observation {
  readonly surface: Surface
  readonly operation: string
  readonly expected: unknown
  readonly actual: unknown
}
async function compare(surface: Surface, connect: (origin: string) => Connection) {
  const types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url)),
    place = await makePlace()
  let office = openOffice(place, { types })
  try {
    const { port } = await office.listen({ port: 0 })
    const origin = 'http://127.0.0.1:' + port,
      client = connect(origin)
    const team = await company(office, 'acme'),
      editor = await joins(office, team, 'clara', 'editor')
    const writer = await agentOf(editor),
      api = client(writer)
    const id = idIn(await team.boss.do('create', { type: 'deck', title: 'Movement', in: team.shared }))
    const slide = 'Slide 2'
    for (const [index, target] of ['Slide 1', slide].entries()) {
      await team.boss.edit(id, [{ edit: 'addSlide', where: 'end', layout: 'Blank' }])
      await team.boss.edit(id, [
        {
          edit: 'addShape',
          kind: 'rect',
          name: index === 0 ? 'Cost' : 'Amount',
          slide: target,
          position: { x: 90 + index * 300, y: 60, width: 240, height: 85 },
        },
      ])
    }
    await team.boss.edit(
      id,
      ['Start', 'Runner'].map((name, i) => ({
        edit: 'addShape',
        kind: 'rect',
        name,
        slide,
        position: { x: 50 + i * 150, y: 270, width: 100, height: 70 },
      })),
    )
    const observations: Observation[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const refusal = (operation: string, expected: string, value: unknown) => {
      if (!isRefusal(value)) throw new Error(operation + ' was accepted')
      record(operation, expected, value.refused)
    }
    const read = async (who: OfficeActionClient, place: string) =>
      good(await who.act('fetch', { id, what: 'content', place })).text?.[0]
    const basis = async (who: Caller, service: OfficeActionClient) => {
      const state = good(await service.act('fetch', { id, what: 'outline' }))
      return {
        id,
        baseRevision: state.revision,
        request: state.request,
        seen: [state.seen],
        changeId: who.changeId(),
        exactRevision: true,
      }
    }
    const match = { from: 'Slide 1/Cost', to: 'Slide 2/Amount', renameBoth: '!!Profit' }
    const morph = { edit: 'setSlide', slide, transition: 'morph', matches: [match] } satisfies DeckEdit
    const route = { at: 'Slide 2/Runner', trigger: 'Slide 2/Start', durationMs: 600, points: [{ x: 0.25, y: 0 }] }
    const path = { edit: 'setBuilds', slide, paths: [route] } satisfies DeckEdit
    const changes = [morph, path]
    const details = (name: string) => ({ id, what: 'capabilities', place: 'deck.' + name }) as const
    for (const change of changes) {
      const command = good(await api.act('fetch', details(change.edit))).operations?.[0]
      record(
        'discover ' + change.edit,
        ['editor', 'allowed', true],
        [
          command?.role,
          command?.permission,
          JSON.stringify(command?.schema ?? {}).includes(change === morph ? 'renameBoth' : 'trigger'),
        ],
      )
    }
    const before = await read(api, match.to)
    if (before?.id === undefined) throw new Error('Missing original amount')
    const rollback = await api.act('edit', {
      ...(await basis(writer, api)),
      edits: [morph, { ...path, paths: [{ ...route, trigger: 'Slide 2/Missing' }] }],
    })
    refusal('mixed operation with missing trigger', 'invalid', rollback)
    record('invalid path rolls back pair rename', true, (await read(api, match.to))?.id === before.id)
    const stale = await basis(writer, api)
    await team.boss.edit(id, [{ edit: 'setNotes', slide, text: 'Presenter copy' }])
    refusal('reject stale transition revision', 'changed_since', await api.act('edit', { ...stale, edits: changes }))
    const pending = good(api.prepare('edit', { ...(await basis(writer, api)), edits: changes }))
    const first = good(await pending.send()),
      retry = good(await pending.send())
    record(
      'retry one pair and path change',
      [true, true],
      [retry.revision === first.revision, retry.change === first.change],
    )
    const inspect = async (service: OfficeActionClient, stage: string) => {
      const named = await read(service, 'Slide 2/!!Profit'),
        moving = await read(service, route.at + '/at 300 ms')
      record(stage + ' paired origin', { match: 'name', from: 'Slide 1/!!Profit' }, named?.morph)
      record(stage + ' path', { durationMs: 600, trigger: route.trigger, points: route.points }, moving?.motionPath)
      record(stage + ' midpoint', { x: 120, y: 0 }, moving?.motion?.offset)
    }
    await inspect(api, 'saved')
    await office.close()
    office = openOffice(place, { types, origin })
    await office.listen({ port })
    const back = await agentOf(editor.on(office)),
      live = client(back)
    await inspect(live, 'after restart')
    const outsider = client(await agentOf((await company(office, 'outside')).boss))
    refusal(
      'foreign organization read',
      'not_found',
      await outsider.act('fetch', { id, what: 'content', place: route.at }),
    )
    const shared = { ...team, boss: team.boss.on(office) }
    const viewer = await agentOf(await joins(office, shared, 'reader', 'viewer')),
      reader = client(viewer)
    await inspect(reader, 'viewer')
    for (const edit of changes) {
      record(
        'viewer discovery ' + edit.edit,
        'denied',
        good(await reader.act('fetch', details(edit.edit))).operations?.[0]?.permission,
      )
      refusal(
        'viewer edit ' + edit.edit,
        'not_allowed',
        await reader.act('edit', { ...(await basis(viewer, reader)), edits: [edit] }),
      )
    }
    const undo = good(await live.act('undo', { of: [idIn(first, 'change')], changeId: back.changeId() }))
    record('undo restores original amount', true, (await read(live, match.to))?.id === before.id)
    record('undo removes path', true, (await read(live, route.at))?.motionPath === undefined)
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect(live, 'after redo')
    process.stdout.write('TRANSITION_COMPARISON ' + JSON.stringify(observations) + '\n')
    return observations.map((o) => o.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D11 D06 compares native pairs and trigger paths through the installed client after restart [cap:SL-40] [cap:SL-41] [cap:CMD-DECK-SET-SLIDE] [cap:CMD-DECK-SET-BUILDS]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(25)
  })
}, 120000)
it('D11 D06 compares native pairs and trigger paths across HTTP and MCP after restart [cap:SL-40] [cap:SL-41] [cap:CMD-DECK-SET-SLIDE] [cap:CMD-DECK-SET-BUILDS]', async () => {
  const http = await compare(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(http).toEqual(mcp)
}, 120000)
