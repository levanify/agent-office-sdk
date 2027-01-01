import { Schema } from 'effect'
import { actionClient, actions, isRefusal, type OfficeActionClient } from '@office/core'
import type { DocumentEdit } from '@office/doc'
import type { WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
async function exercise(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { boss, acme, mia, office, origin } = files
    const actor = await agentOf(mia),
      other = await agentOf(mia),
      outsider = await agentOf((await company(office, 'other')).boss),
      reader = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    const connect = access(origin)
    const results: unknown[] = []
    const workbook = await sheetWith(boss, 'Costs', [[10, 20]], acme.shared)
    const memo = idIn(await boss.do('create', { type: 'document', title: 'Notice', in: acme.shared }))
    await boss.edit(memo, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'First' }, { paragraph: 'Last' }] },
    ])
    for (const id of [workbook, memo]) {
      const sheet = id === workbook,
        place = sheet ? 'Sheet1!A1' : 'paragraph 1',
        second = sheet ? 'Sheet1!B1' : 'paragraph 2'
      const rows: {
        readonly surface: string
        readonly operation: string
        readonly expected: unknown
        readonly actual: unknown
      }[] = []
      const check = (operation: string, expected: unknown, actual: unknown) => {
        expect(actual, surface + ' ' + place + ' ' + operation).toEqual(expected)
        rows.push({ surface, operation, expected, actual })
      }
      const outcome = (reply: unknown) => (isRefusal(reply) ? reply.refused : 'ok')
      const change = (at: string, value: number) =>
        sheet
          ? ({ edit: 'setCells', at, values: [[value]] } satisfies WorkbookEdit)
          : ({ edit: 'setText', at, text: String(value) } satisfies DocumentEdit)
      const query = { id, what: 'capabilities', place: sheet ? 'spreadsheet.setCells' : 'document.setText' } as const
      const read = async (at: string) => {
        const response = good(await connect(actor).act('fetch', { id, what: 'content', place: at }))
        return sheet ? response.cells?.[0]?.[0]?.value : response.text?.[0]?.text
      }
      const before = sheet ? 10 : 'First',
        typed = sheet ? 77 : '77',
        remote = sheet ? 88 : '88'
      const queue = async (batch: boolean) => {
        const view = good(await connect(actor).act('fetch', { id, what: 'content', place }))
        const edits = [change(place, 77)]
        if (batch) edits.push(change(second, 99))
        return Schema.decodeUnknownSync(actions.edit.input)(
          JSON.parse(
            JSON.stringify({
              id,
              request: view.request,
              seen: [view.seen],
              reliedOn: [view.seen],
              baseRevision: view.revision,
              edits,
              changeId: actor.changeId(),
            }),
          ),
        )
      }
      check('initial value', before, await read(place))
      const pending = await queue(false)
      await boss.edit(id, [change(second, 88)])
      const resume = connect(actor)
      const checkpoint = { ...query, request: pending.request, seen: pending.seen }
      check(
        'another session of the same editor',
        'other_request',
        outcome(await connect(other).act('fetch', checkpoint)),
      )
      check('foreign file', 'not_found', outcome(await connect(outsider).act('fetch', query)))
      check('viewer permission', 'denied', good(await connect(reader).act('fetch', query)).operations?.[0]?.permission)
      const accessNow = good(await resume.act('fetch', checkpoint))
      check(
        'current operation and permission',
        [query.place, 'editor', 'allowed'],
        [accessNow.operations?.[0]?.id, accessNow.operations?.[0]?.role, accessNow.operations?.[0]?.permission],
      )
      check(
        'checkpoint revision and generation',
        [pending.baseRevision + 1, true],
        [accessNow.revision, pending.changeId.startsWith(accessNow.generation + '-')],
      )
      check(
        'generation changed',
        'went_back',
        outcome(await resume.act('edit', { ...pending, changeId: 'g999-wrong-generation' })),
      )
      const sent = good(await good(resume.prepare('edit', pending)).send())
      check('accept once', ['done', accessNow.revision + 1], [sent.status, sent.revision])
      const repeated = good(await connect(actor).act('edit', pending))
      check(
        'lost reply',
        [true, true],
        [idIn(repeated, 'change') === idIn(sent, 'change'), repeated.revision === sent.revision],
      )
      check('preserve independent change', [typed, remote], [await read(place), await read(second)])
      check(
        'one id for one batch',
        'invalid',
        outcome(await resume.act('edit', { ...pending, edits: [change(place, 99)] })),
      )
      const undone = good(await resume.act('undo', { of: [idIn(sent, 'change')], changeId: actor.changeId() }))
      check('undo alone', [before, remote], [await read(place), await read(second)])
      good(await resume.act('undo', { of: [idIn(undone, 'change')], changeId: actor.changeId() }))
      check('redo alone', [typed, remote], [await read(place), await read(second)])
      const collided = await queue(true)
      await boss.edit(id, [change(place, 55)])
      check('collision', 'changed_since', outcome(await connect(actor).act('edit', collided)))
      check('retry collision', 'changed_since', outcome(await connect(actor).act('edit', collided)))
      check('no partial write', [sheet ? 55 : '55', remote], [await read(place), await read(second)])
      process.stdout.write((sheet ? 'RECOVER_SHEET ' : 'RECOVER_DOC ') + JSON.stringify(rows) + '\n')
      results.push(...rows.map((r) => r.actual))
    }
    return results
  } finally {
    await files.close()
  }
}
it('M01 E05 rechecks offline edit checkpoints and reconciles once through the installed SDK [cap:SH-67] [cap:DO-63]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(32)
}, 120000)
it('M01 E05 rechecks offline edit checkpoints and reconciles once over HTTP and MCP [cap:SH-67] [cap:DO-63]', async () => {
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
