import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (agent: Caller, origin: string) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, origin } = files
    const agent = await agentOf(boss)
    const client = connect(agent, origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Word endings', in: files.acme.shared }))
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly actual: unknown
      readonly expected: unknown
    }[] = []
    function record(operation: string, expected: unknown, actual: unknown) {
      expect(actual).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: ['Cover', 'Annex', 'Aside'].map((paragraph) => ({ paragraph })) },
      { edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 2' } },
    ])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.setSection' }))
      .operations?.[0]
    const properties = Schema.decodeUnknownSync(
      Schema.Struct({ properties: Schema.Record(Schema.String, Schema.Unknown) }),
    )(info?.schema).properties

    record(
      'discover automatic word breaks',
      ['editor', 'allowed', true],
      [info?.role, info?.permission, Object.hasOwn(properties, 'hyphenation')],
    )
    const policy = { language: 'en-US', zone: 7.5, exceptions: ['hyp-henation', 'associate'] }
    const rule = { hyphenation: policy }
    const command = async (how: Readonly<Record<string, unknown>>) => {
      const answer = good(await client.act('fetch', { id, what: 'outline' }))
      return {
        id,
        baseRevision: answer.revision,
        request: answer.request,
        seen: [answer.seen],
        changeId: agent.changeId(),
        edits: [{ edit: 'setSection', section: 'all', ...how }],
      }
    }
    const stale = await command({ hyphenation: null })
    const apply = good(client.prepare('edit', await command(rule)))
    const [sent, retry] = [good(await apply.send()), good(await apply.send())]
    record(
      'retry section change',
      { revision: 2, retry: 2, same: true },
      {
        revision: sent.revision,
        retry: retry.revision,
        same: sent.change !== undefined && sent.change === retry.change,
      },
    )

    async function inspect(operation: string, revision: number, enabled: boolean) {
      const answer = good(await client.act('fetch', { id, what: 'outline' }))
      const titles = answer.outline?.filter((entry) => /^section [12]$/.test(entry.place)).map((entry) => entry.title)
      record(
        operation,
        [revision, 2, enabled, enabled],
        [
          answer.revision,
          titles?.length,
          titles?.every((title) => title.includes('en-US hyphenation, 7.5 pt zone, 2 exceptions')),
          titles?.every((title) => title.includes('hyp-henation')),
        ],
      )
    }
    await inspect('apply to both sections', 2, true)
    const conflict = await client.act('edit', stale)
    if (!isRefusal(conflict)) throw Error('Overwrote newer hyphenation')
    record('refuse concurrent overwrite', 'changed_since', conflict.refused)
    const invalid = await client.act('edit', await command({ hyphenation: { ...policy, exceptions: ['ab--cde'] } }))
    if (!isRefusal(invalid)) throw Error('Accepted malformed exception')
    record('reject malformed spelling', 'invalid', invalid.refused)
    await inspect('refusals preserve both sections', 2, true)
    if (sent.change === undefined) throw Error('No word break change')
    const undone = good(await client.act('undo', { of: [sent.change], changeId: agent.changeId() }))
    await inspect('undo word breaks', 3, false)

    good(await client.act('undo', { of: [idIn(undone, 'change')], changeId: agent.changeId() }))
    await inspect('restore word breaks', 4, true)
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = good(await viewer.act('fetch', { id, what: 'outline' }))
    record('viewer cannot read custom spelling', false, JSON.stringify(basis).includes('hyp-henation'))
    const blocked = await viewer.act('edit', {
      id,
      baseRevision: basis.revision,
      request: basis.request,
      seen: [basis.seen],
      changeId: person.changeId(),
      edits: [{ edit: 'setSection', section: 'all', hyphenation: null }],
    })
    if (!isRefusal(blocked)) throw Error('Viewer removed word breaks')
    record(
      'deny viewer removal',
      { refused: 'not_allowed', revision: 4 },
      { refused: blocked.refused, revision: good(await client.act('fetch', { id, what: 'outline' })).revision },
    )
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'outline' })
    if (!isRefusal(denied)) throw Error('Foreign word break details disclosed')
    expect(denied.message).not.toMatch(/Aside|Annex|hyp-henation|associate/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('WORD_BREAK_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W04 T13 controls Word dictionary overrides across the installed SDK and both transports [cap:DO-26] [cap:CMD-DOCUMENT-SET-SECTION]', async () => {
  await withInstalledClient(async (connect) => {
    const sdk = await compare('sdk', connect)
    const http = await compare('http', (agent, origin) => {
      const caller = overHttp(agent, origin).caller
      return actionClient((name, body) => caller.send(name, body))
    })
    const mcp = await compare('mcp', (agent, origin) => {
      const caller = overMcp(agent, origin)
      return actionClient((name, body) => caller.send(name, body))
    })

    expect(http).toEqual(sdk)
    expect(mcp).toEqual(sdk)
  })
}, 180_000)
