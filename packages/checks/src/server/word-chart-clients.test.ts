import { OfficePackage } from '@office/ooxml'
import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { given, importCopy, openFiles, sheetWith } from './changed-in-office.ts'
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
    const id = idIn(await boss.do('create', { type: 'document', title: 'Tax forecast', in: files.acme.shared }))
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
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'North sales increased' }] }])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.addChart' }))
      .operations?.[0]
    const schema = JSON.stringify(info?.schema ?? {})
    record(
      'discover chart',
      ['allowed', true, true, true],
      [
        info?.permission,
        schema.includes('"range"'),
        schema.includes('"seriesIn"'),
        schema.includes('"sourceRevision"'),
      ],
    )
    const read = async (place: string, who = client) => good(await who.act('fetch', { id, what: 'object', place }))
    const command = async (
      place: string,
      edits: readonly (Readonly<Record<string, unknown>> & { readonly edit: string })[],
    ) => {
      const base = await read(place)
      return {
        id,
        exactRevision: true,
        baseRevision: base.revision,
        request: base.request,
        seen: [base.seen],
        changeId: agent.changeId(),
        edits: [...edits],
      }
    }
    const chart = 'chart 1',
      range = 'Sheet1!A1:C3'
    const model = await sheetWith(
      boss,
      'Plan',
      [
        ['Market', 'Sales', 'Costs'],
        ['North', 210, 81],
        ['South', 415, 162],
      ],
      files.acme.shared,
    )
    const sourceRevision = good(await client.act('fetch', { id: model, what: 'content', place: range })).revision
    const data = { artifact: model, sourceRevision, range, seriesIn: 'columns' }
    const insert = good(
      client.prepare(
        'edit',
        await command('paragraph 1', [
          { edit: 'addChart', kind: 'column', where: { after: 'paragraph 1' }, title: 'Plan', data },
        ]),
      ),
    )
    const first = good(await insert.send()),
      again = good(await insert.send())
    if (first.change === undefined) throw Error('Missing first change')
    record('retry insertion', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    const inspect = async (who = client, file = id) => {
      const result = good(await who.act('fetch', { id: file, what: 'object', place: chart }))
      const item = result.objects?.find((o) => o.kind === 'chart')
      if (item?.text === undefined) throw Error('Missing chart')
      return item.text.split('\n').slice(0, 4)
    }
    const columns = ['A column chart: Plan', 'Label | Sales | Costs', 'North | 210 | 81', 'South | 415 | 162']
    record('linked columns', columns, await inspect())
    const link = { edit: 'setChartData', chart, data }
    const stale = await command(chart, [link])
    const colour = { edit: 'setSeries', chart, series: 'Sales', colour: '#5A81C2' }
    good(await client.act('edit', await command(chart, [colour])))
    const reject = async (operation: string, reason: string, payload: typeof stale, who = client) => {
      const reply = await who.act('edit', payload)
      record(operation, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }
    await reject('stale document', 'changed_since', stale)
    await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[783]] }])
    await reject('stale source', 'invalid', await command(chart, [link]))
    record('preserve prior data before refresh', columns, await inspect())
    const refreshAt = (revision: number) => ({
      edit: 'updateLinks',
      links: [chart],
      sourceRevisions: [{ artifact: model, revision }],
    })
    await reject('reject unreviewed refresh', 'invalid', await command(chart, [refreshAt(sourceRevision)]))
    const reviewed = good(await client.act('fetch', { id: model, what: 'content', place: range })).revision
    const refresh = good(await client.act('edit', await command(chart, [refreshAt(reviewed)])))
    if (refresh.change === undefined) throw Error('Missing refresh')
    const latest = ['A column chart: Plan', 'Label | Sales | Costs', 'North | 783 | 81', 'South | 415 | 162']
    record('refresh linked values', latest, await inspect())
    const bytes = await given(boss, id),
      returned = await importCopy(boss, id, 'docx', bytes, files.acme.shared)
    record('reopen Word copy', latest, await inspect(client, returned))
    const saved = OfficePackage.open(bytes)
    const xml = saved.relations('word/document.xml').find((relation) => relation.type.endsWith('/chart'))?.target
    if (xml === undefined) throw Error('Missing chart part')
    const part = saved.text(xml) ?? ''
    const embedded = saved.relations(xml).find((rel) => rel.type.endsWith('/package'))?.target
    const raw = embedded === undefined ? undefined : saved.bytes(embedded)
    if (!raw) throw Error('Missing workbook')
    const workbook = OfficePackage.open(raw)
    const sheets = workbook.paths
      .filter((path) => /^xl\/worksheets\/sheet\d+\.xml$/.test(path))
      .map((path) => workbook.text(path))
      .join('')
    record(
      'persist series colour, chart and worksheet',
      [true, true, false, true, false],
      [
        part.includes('5A81C2'),
        part.includes('>783<'),
        part.includes('>210<'),
        sheets.includes('>783<'),
        sheets.includes('>210<'),
      ],
    )
    good(await client.act('undo', { of: [refresh.change], changeId: agent.changeId() }))
    record('undo refresh', columns, await inspect())
    const transpose = { edit: 'setChartData', chart, data: { artifact: model, range, seriesIn: 'rows' } }
    await reject(
      'invalid series after rebind',
      'invalid',
      await command(chart, [transpose, { ...colour, series: 'Unknown' }]),
    )
    record('rollback after refused series', columns, await inspect())
    good(await client.act('edit', await command(chart, [transpose])))
    const rowsOfData = ['A column chart: Plan', 'Label | North | South', 'Sales | 783 | 415', 'Costs | 81 | 162']
    record('switch linked roles', rowsOfData, await inspect())
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = await read(chart, viewer)
    record('viewer chart', rowsOfData, await inspect(viewer))
    await reject(
      'deny viewer',
      'not_allowed',
      {
        ...(await command(chart, [transpose])),
        request: basis.request,
        seen: [basis.seen],
        changeId: person.changeId(),
      },
      viewer,
    )
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: chart })
    if (!isRefusal(denied)) throw Error('Foreign document disclosed')
    expect(denied.message).not.toMatch(/North|783|Sales|Plan/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO41_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('H03 H09 T13 refreshes and reopens a Word chart through the installed client [cap:DO-41]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(17)
  })
}, 120_000)
it('H03 H09 compares linked Word chart roles and permissions on HTTP and MCP [cap:DO-41]', async () => {
  const http = await compare('http', (agent, origin) => {
    const caller = overHttp(agent, origin).caller
    return actionClient((name, body) => caller.send(name, body))
  })
  const mcp = await compare('mcp', (agent, origin) => {
    const caller = overMcp(agent, origin)
    return actionClient((name, body) => caller.send(name, body))
  })
  expect(http).toEqual(mcp)
}, 120_000)
