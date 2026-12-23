import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { groupOn } from './shape-places.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller, origin: string) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, office, acme, origin } = files
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Review', in: acme.shared }))
    const box = (name: string, x: number) => ({
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'rect',
      name,
      position: { x, y: 300, width: 80, height: 60 },
    })
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Revenue grew' },
      box('One', 90),
      box('Two', 210),
      box('Three', 330),
    ])
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, `${surface} ${operation}`).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const agent = await agentOf(await joins(office, acme, 'cole', 'commenter')),
      client = connect(agent, origin)
    const comments = async (place?: string, reader = client) => {
      const reply = await reader.act('fetch', { id, what: 'comments', ...(place === undefined ? {} : { place }) })
      return isRefusal(reply) ? reply.refused : (reply.comments ?? [])
    }
    const listed = async (place?: string) => {
      const found = await comments(place)
      if (typeof found === 'string') throw new Error(`Discussions were refused: ${found}`)
      return found
    }
    const shown = async (place?: string) => (await listed(place)).map((c) => [c.place, c.text, c.open])
    const send = async (edit: { readonly edit: string } & Record<string, unknown>, changeId = agent.changeId()) => {
      const basis = good(await client.act('fetch', { id, what: 'outline' }))
      const { revision, request, seen } = basis
      return client.act('edit', { id, baseRevision: revision, request, seen: [seen], changeId, edits: [edit] })
    }
    const outcome = async (edit: { readonly edit: string } & Record<string, unknown>) => {
      const reply = await send(edit)
      return isRefusal(reply) ? reply.refused : reply.status
    }
    record('comment on a shape', 'done', await outcome({ edit: 'addComment', at: 'Slide 1/One', text: 'Bigger?' }))
    record(
      'comment on words',
      'done',
      await outcome({ edit: 'addComment', at: 'Slide 1/Title 1 "Revenue"', text: 'Net?' }),
    )
    record('missing words', 'deleted', await outcome({ edit: 'addComment', at: 'Slide 1/Title 1 "Cost"', text: 'x' }))
    const group = (shapes: readonly string[]) => boss.edit(id, [{ edit: 'groupShapes', group: true, shapes }])
    await group(['Slide 1/One', 'Slide 1/Two'])
    await boss.edit(id, [{ edit: 'groupShapes', group: false, shapes: [await groupOn(boss, id)] }])
    await group(['Slide 1/One', 'Slide 1/Three'])
    const [root] = await listed('Slide 1/One')
    if (root === undefined) throw new Error('The thread left its shape')
    const answer = { edit: 'replyToComment', comment: root.id, text: 'Yes' },
      key = agent.changeId()
    const first = good(await send(answer, key)),
      again = good(await send(answer, key))
    record('retry one reply', true, first.change === again.change)
    record(
      'regrouped shape',
      [
        ['Slide 1/One', 'Bigger?', true],
        ['Slide 1/One', 'Yes', true],
      ],
      await shown('Slide 1/One'),
    )
    record('quoted words', [['Slide 1/Title 1 "Revenue"', 'Net?', true]], await shown('Slide 1/Title 1'))
    await boss.edit(id, [
      { edit: 'setText', at: 'Slide 1/Title 1', text: 'Profit grew' },
      { edit: 'addSlide', layout: 'Blank', where: 'start' },
    ])
    record('changed words', [['Slide 2/Title 1', 'Net?', true]], await shown('Slide 2/Title 1'))
    record('resolve', 'done', await outcome({ edit: 'resolveComment', comment: root.id, open: false }))
    record(
      'closed thread',
      [false, false],
      (await listed('Slide 2/One')).map((c) => c.open),
    )
    record('reply to closed', 'refused', isRefusal(await send({ ...answer, text: 'Late' })) ? 'refused' : 'done')
    record('reopen', 'done', await outcome({ edit: 'resolveComment', comment: root.id, open: true }))
    await boss.edit(id, [{ edit: 'deleteShapes', shapes: ['Slide 2/One'] }])
    record(
      'deleted shape',
      ['A place that was deleted', 'A place that was deleted'],
      (await listed()).flatMap((c) => (c.text === 'Net?' ? [] : [c.place])),
    )
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    record('viewer reads', 'not_allowed', await comments(undefined, connect(viewer, origin)))
    const outsider = await agentOf((await company(office, 'outside')).boss)
    record('other tenant', 'not_found', await comments(undefined, connect(outsider, origin)))
    process.stdout.write('SLIDE_DISCUSSION_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('P05 D13 discusses a shape and quoted words through regrouping, edits and deletion with the installed SDK [cap:SL-52]', async () => {
  expect(await withInstalledClient(async (connect) => compare('sdk', connect))).toHaveLength(14)
}, 120000)
it('P05 D13 discusses the same shape and quoted words over HTTP and MCP [cap:SL-52]', async () => {
  const http = await compare('http', (who, origin) =>
    actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare('mcp', (who, origin) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
  expect(mcp).toEqual(http)
}, 120000)
