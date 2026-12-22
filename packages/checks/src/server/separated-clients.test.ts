import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, joins, numberIn, type Caller } from './test-office.ts'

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
    const id = await sheetWith(
      boss,
      'Stores',
      [
        ['Store', 'Code', 'Total'],
        ['Kyoto', '0007', '=6*7'],
      ],
      acme.shared,
    )
    const revision = numberIn(await boss.read(id))
    const request = { id, format: 'tsv', place: 'Sheet1' } as const
    const result = await who.act('download', request)
    check('download current', 'ready', isRefusal(result) ? result.refused : result.status)
    const download = good(result)
    async function bytes(url: string | undefined) {
      if (url === undefined) throw Error('Missing download address')
      const response = await fetch(url)
      expect(response.ok).toBe(true)
      return {
        media: response.headers.get('content-type')?.split(';')[0],
        body: new TextDecoder('utf-8', { ignoreBOM: true }).decode(await response.arrayBuffer()),
      }
    }
    const original = '\uFEFFStore\tCode\tTotal\r\nKyoto\t0007\t42\r\n'
    const first = await bytes(download.url)
    check('TSV media type', 'text/tab-separated-values', first.media)
    check('UTF8 and leading zeros', original, first.body)
    check('unchanged revision', revision, numberIn(await boss.read(id)))
    check('read-only viewer', original, (await bytes(good(await viewer.act('download', request)).url)).body)
    const outsider = await foreign.act('download', request)
    check('different tenant', 'not_found', isRefusal(outsider) ? outsider.refused : outsider.status)
    const range = await who.act('download', { ...request, place: 'Sheet1!A1' })
    check('reject range', 'invalid', isRefusal(range) ? range.refused : range.status)
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A2', values: [['Tokyo']] }])
    check('saved revision', original, (await bytes(good(await who.act('download', { ...request, revision })).url)).body)
    const denied = await viewer.act('download', { ...request, revision })
    check('viewer history', 'not_allowed', isRefusal(denied) ? denied.refused : denied.status)
    check(
      'new sheet values',
      original.replace('Kyoto', 'Tokyo'),
      (await bytes(good(await who.act('download', request)).url)).body,
    )
    check(
      'prior download retry',
      original,
      (await bytes(good(await who.act('download', { ...request, revision })).url)).body,
    )
    process.stdout.write('DELIMITED_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('T14 F11 reads delimited worksheet values and permissions using the installed SDK [cap:SH-76]', async () => {
  expect(await withInstalledClient(async (connect) => inspect('sdk', () => connect))).toHaveLength(11)
}, 120000)
it('T14 F11 compares current and historical tab downloads across HTTP and MCP [cap:SH-76]', async () => {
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
