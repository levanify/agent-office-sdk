import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { openFiles, sheetWith, sent } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

import { OfficePackage } from '@office/ooxml'
const main = 'xl/workbook.xml'
const project = 'xl/objects/opaque.bin'
const code = 'application/vnd.ms-office.vbaProject'
const rel = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject'
async function received(url: string | undefined) {
  if (url === undefined) throw Error('Missing download address')
  const response = await fetch(url)
  expect(response.ok).toBe(true)
  return OfficePackage.open(new Uint8Array(await response.arrayBuffer()))
}
type Connect = (who: Caller) => OfficeActionClient
async function inspect(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { boss, mia, office, acme, origin } = files
    const actor = await agentOf(mia, true),
      connect = access(origin),
      viewer = connect(await agentOf(await joins(office, acme, 'viewer', 'viewer')))
    const who = connect(actor),
      foreign = connect(await agentOf((await company(office, 'outside')).boss))
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    function check(operation: string, expected: unknown, actual: unknown) {
      expect(actual, surface + ' ' + operation).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const base = await sheetWith(boss, 'Estimates', [[21, '=A1*2']], acme.shared)
    const bytes = await received(idIn(await boss.do('download', { id: base, format: 'office' }), 'url'))
    const book = bytes.bytes(main)
    if (!book) throw Error('Missing workbook')
    bytes.setBytes(main, book, 'application/vnd.ms-excel.sheet.macroEnabled.main+xml')
    bytes.setBytes(project, Uint8Array.of(1, 3, 7, 9), code)
    bytes.relate(main, rel, project)
    const id = idIn(
      await boss.do('create', {
        type: 'spreadsheet',
        title: 'Forecast',
        in: acme.shared,
        from: await sent(boss, 'Forecast.xlsm', bytes.save()),
        asNew: true,
      }),
    )
    const prior = numberIn(await boss.read(id))
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!C1', values: [[41]] }])
    const revision = numberIn(await boss.read(id))
    const download = good(await who.act('download', { id, format: 'office' }))
    const pack = await received(download.url)
    check('project bytes', [1, 3, 7, 9], Array.from(pack.bytes(project) ?? []))
    check('project content type', code, pack.contentType(project))
    check(
      'internal target',
      true,
      pack.relations(main).some((r) => r.type === rel && r.target === project && !r.external),
    )
    check('edited value', true, pack.text('xl/worksheets/sheet1.xml')?.includes('>41<'))
    check('preserved formula', true, pack.text('xl/worksheets/sheet1.xml')?.includes('>A1*2<'))
    const retained = ['VBA project 1 and its linked parts were preserved byte for byte. No macros were run.']
    check('retained notice', retained, download.notes ?? [])
    const clean = good(await viewer.act('download', { id, format: 'office' }))
    check('clean removal', false, (await received(clean.url)).has(project))
    check('omission notice', ['VBA project 1 was omitted from this copy.'], clean.notes ?? [])
    check('full retry', retained, good(await who.act('download', { id, format: 'office' })).notes ?? [])
    const other = await foreign.act('download', { id, format: 'office' })
    check('different tenant', 'not_found', isRefusal(other) ? other.refused : other.status)
    const current = good(await viewer.act('download', { id, format: 'office', revision }))
    check('explicit current viewer', 'clean', current.copy)
    expect(prior).toBeLessThan(revision)
    const history = await viewer.act('download', { id, format: 'office', revision: prior })
    check('historical viewer', 'not_allowed', isRefusal(history) ? history.refused : history.status)
    check('unchanged revision', revision, numberIn(await boss.read(id)))
    process.stdout.write('PART_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('F05 verifies opaque project notices and bytes with the installed SDK [cap:SH-77] [cap:SH-73]', async () => {
  expect(await withInstalledClient(async (connect) => inspect('sdk', () => connect))).toHaveLength(13)
}, 120000)
it('F05 reports the same workbook fidelity and access decisions over HTTP and MCP [cap:SH-77] [cap:SH-73]', async () => {
  const http = await inspect(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await inspect(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120000)
