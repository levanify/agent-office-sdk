import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { joinedTypes } from '@office/server'
import type { DeckEdit } from '@office/deck'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
type Observation = {
  readonly operation: string
  readonly expected: unknown
  readonly actual: unknown
  readonly surface: string
}

const source = 'Slide 1/Sample'
const targets = ['Slide 1/First', 'Slide 1/Second']
const commands = [{ edit: 'copyFormat', source, targets, attributes: ['fill', 'line'] }] satisfies DeckEdit[]
const copy = { edit: 'copyFormat', source, targets, attributes: ['fill'] } satisfies DeckEdit
const painted = (name: string, fill: string) =>
  ({ edit: 'setShapeStyle', shapes: [name], look: { fill } }) satisfies DeckEdit
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: (origin: string) => Connect) {
  const types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))
  const place = await makePlace()
  let office = openOffice(place, { types })
  try {
    const { port } = await office.listen({ port: 0 })
    const origin = 'http://127.0.0.1:' + port
    const client = connect(origin)
    const team = await company(office, 'acme')
    const editor = await joins(office, team, 'clara', 'editor')
    const writer = await agentOf(editor)
    const sdk = client(writer)
    const id = idIn(await team.boss.do('create', { type: 'deck', title: 'Review', in: team.shared }))

    await team.boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end', notes: 'Hidden coaching' },
      ...['Sample', 'First', 'Second'].map(
        (name, index) =>
          ({
            edit: 'addShape',
            kind: 'rect',
            position: { x: index * 200, y: 20, width: 180, height: 60, rotation: 0, flipH: false, flipV: false },
            slide: 'Slide 1',
            text: name,
            name,
            look: {
              fill: index === 0 ? '#883399' : '#EECCBB',
              line: { width: index === 0 ? 3 : 1, colour: '#123456' },
            },
          }) satisfies DeckEdit,
      ),
    ])
    const observations: Observation[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const refusal = (operation: string, expected: string, result: unknown) => {
      if (!isRefusal(result)) throw Error(operation + ' was accepted')
      record(operation, expected, result.refused)
    }
    const detail = (edit: string) => ({ id, what: 'capabilities', place: 'deck.' + edit }) as const
    for (const change of commands) {
      const command = good(await sdk.act('fetch', detail(change.edit))).operations?.[0]
      const fields = Schema.decodeUnknownSync(
        Schema.Struct({ properties: Schema.Record(Schema.String, Schema.Unknown) }),
      )(command?.schema)
      const keys = Object.keys(change)
        .filter((key) => key !== 'edit')
        .toSorted()
      record(
        'discover ' + change.edit,
        ['deck.' + change.edit, 'editor', 'allowed', keys],
        [command?.id, command?.role, command?.permission, keys.filter((k) => k in fields.properties)],
      )
    }
    const outline = { id, what: 'outline' } as const
    const basis = async (who: Caller, connection: OfficeActionClient) => {
      const read = good(await connection.act('fetch', outline))
      return { id, baseRevision: read.revision, request: read.request, seen: [read.seen], changeId: who.changeId() }
    }

    const object = (name: string) => ({ id, what: 'object', place: 'Format of ' + name }) as const
    const formats = object(source)
    const info = Schema.Struct({
      attributes: Schema.Array(Schema.String),
      fill: Schema.Struct({ kind: Schema.Literal('solid'), ink: Schema.Struct({ colour: Schema.String }) }),
      line: Schema.Struct({ width: Schema.Finite }),
    })
    const inspect = async (connection: OfficeActionClient, operation: string, expected: readonly unknown[]) => {
      const states = []
      for (const name of [source, ...targets]) {
        const result = good(await connection.act('fetch', object(name)))
        expect(JSON.stringify(result.objects)).not.toContain('Hidden coaching')
        const item = result.objects?.[0]
        if (item?.kind !== 'format' || item.text === undefined) throw Error('Missing format')
        const { attributes, fill, line } = Schema.decodeUnknownSync(info)(JSON.parse(item.text))
        expect(attributes).toEqual(['fill', 'line', 'effects', 'text', 'paragraph'])
        states.push([item.place, fill.ink.colour, line.width])
      }
      record(operation, expected, states)
    }
    const initial = [source, '#883399', 3]
    const before = targets.map((name) => [name, '#EECCBB', 1])
    const after = targets.map((name) => [name, '#883399', 3])
    const styled = [initial, ...after]
    await inspect(sdk, 'inspect initial formats', [initial, ...before])
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: commands }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record(
      'copy formatting to two targets once',
      [2, 2, true],
      [first.revision, retry.revision, retry.change === first.change],
    )
    await inspect(sdk, 'inspect both after copy', styled)
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office)),
      live = client(back)

    await inspect(live, 'after restart', styled)
    const outside = client(await agentOf((await company(office, 'outside')).boss))
    refusal('outside organization', 'not_found', await outside.act('fetch', formats))
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })

    refusal('unknown source', 'invalid', await send({ ...copy, source: 'Slide 1/Absent' }))
    refusal('unknown second target', 'invalid', await send({ ...copy, targets: ['Slide 1/First', 'Slide 1/Absent'] }))
    refusal('self', 'invalid', await send({ ...copy, targets: [source] }))
    refusal('repeated target', 'invalid', await send({ ...copy, targets: ['Slide 1/First', 'Slide 1/First'] }))
    refusal('repeat attribute', 'invalid', await send({ ...copy, attributes: ['line', 'line'] }))
    refusal('empty attributes', 'invalid', await send({ ...copy, attributes: [] }))
    refusal('empty targets', 'invalid', await send({ ...copy, targets: [] }))
    refusal(
      'atomic rollback after valid edit',
      'invalid',
      await send(painted(source, '#778888'), { ...copy, targets: [source] }),
    )
    refusal(
      'atomic rollback after valid copy',
      'invalid',
      await send({ ...copy, source: 'Slide 1/First', targets: [source] }, painted('Slide 1/Absent', '#778888')),
    )
    await inspect(live, 'no partial changes', styled)
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [painted(source, '#112244')])
    refusal(
      'changed sample',
      'changed_since',
      await live.act('edit', { ...stale, changeId: back.changeId(), edits: commands }),
    )
    refusal(
      'stale request',
      'changed_since',
      await live.act('edit', { ...stale, exactRevision: true, edits: commands }),
    )
    const updated = [source, '#112244', 3]
    const retained = [updated, ...after]
    await inspect(live, 'later source edits leave targets untouched', retained)
    const undo = good(await live.act('undo', { of: [idIn(first, 'change')], changeId: back.changeId() }))
    await inspect(live, 'undo leaves peer source intact', [updated, ...before])
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect(live, 'redo original sample without resampling', retained)
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      await inspect(other, role + ' may inspect format', retained)
      for (const change of commands) {
        const command = good(await other.act('fetch', detail(change.edit))).operations?.[0]
        record(role + ' discovery ' + change.edit, 'denied', command?.permission)
        refusal(
          role + ' refusal ' + change.edit,
          'not_allowed',
          await other.act('edit', { ...(await basis(member, other)), edits: [change] }),
        )
      }
    }

    const change = good(await send(copy))
    await inspect(live, 'copy new source fill', [updated, ...targets.map((name) => [name, '#112244', 3])])
    await team.boss.on(office).edit(id, [painted('Slide 1/Second', '#112255')])
    const review = good(await live.act('undo', { of: [idIn(change, 'change')], changeId: back.changeId() }))
    record('competing target fill needs review', 'needs_review', review.status)
    await inspect(live, 'peer target stays intact', [
      updated,
      ['Slide 1/First', '#112244', 3],
      ['Slide 1/Second', '#112255', 3],
    ])
    process.stdout.write('FORMAT_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D08 copies line and fill to two targets with the installed client [cap:SL-13] [cap:CMD-DECK-COPY-FORMAT]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(30)
  })
}, 120_000)
it('D08 compares format transfer, rollback and conflict review over HTTP and MCP [cap:SL-13] [cap:CMD-DECK-COPY-FORMAT]', async () => {
  const http = await compare(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(http).toEqual(mcp)
}, 120_000)
