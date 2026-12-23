import { actionClient, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { structureOf } from '../engines/pdf-structure.ts'
import { pagesIn } from '../engines/read-pages.ts'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
async function exercise(access: (origin: string) => Connect): Promise<readonly unknown[]> {
  const files = await openFiles()
  try {
    const { office, acme, boss, origin } = files,
      connect = access(origin),
      id = idIn(await boss.do('create', { type: 'document', title: 'Report', in: acme.shared }))
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Alpha', 'Bravo', 'Charlie'].flatMap((name, i) => [
          { paragraph: name, named: 'Heading 1', style: { startOnNewPage: i > 0 } },
          { paragraph: `${name} body` },
        ]),
      },
    ])
    const revision = numberIn(await boss.read(id)),
      viewer = connect(await agentOf(await joins(office, acme, 'viewer', 'viewer'))),
      owner = connect(await agentOf(boss)),
      outsider = connect(await agentOf((await company(office, 'outside')).boss)),
      ask = { id, format: 'pdf', place: 'pages 3, 1' } as const
    const seen: unknown[] = []
    for (const client of [owner, viewer]) {
      const ready = good(await client.act('download', ask))
      if (ready.url === undefined) throw Error('Missing PDF address')
      const bytes = new Uint8Array(await (await fetch(ready.url)).arrayBuffer())
      seen.push(
        pagesIn(bytes).map((page) => page.words.map((w) => w.text).join(' ')),
        structureOf(bytes).entries.map(({ title, page }) => `${title} ${page}`),
      )
    }
    for (const place of ['pages 1-9', 'pages 2, 2']) {
      const refused = await viewer.act('download', { ...ask, place })
      expect(refused).not.toHaveProperty('url')
      seen.push(refused)
    }
    seen.push(await outsider.act('download', ask))
    await boss.edit(id, [{ edit: 'replaceText', find: 'Alpha body', replacement: 'Changed body' }])
    seen.push(await viewer.act('download', { ...ask, revision }))
    expect(await owner.act('download', { ...ask, revision })).toHaveProperty('status', 'ready')
    return seen.map((one) =>
      typeof one === 'object' && one !== null && 'refused' in one ? { refused: one.refused } : one,
    )
  } finally {
    await files.close()
  }
}
const expected = [
  ['Charlie Charlie body', 'Alpha Alpha body'],
  ['Charlie 1', 'Alpha 2'],
  ['Charlie Charlie body', 'Alpha Alpha body'],
  ['Charlie 1', 'Alpha 2'],
  { refused: 'invalid' },
  { refused: 'invalid' },
  { refused: 'not_found' },
  { refused: 'not_allowed' },
]
it('T14 prints selected document pages with their contents through the installed SDK [cap:DO-72] [cap:DO-73]', async () => {
  expect(await withInstalledClient(async (connect) => exercise(() => connect))).toEqual(expected)
}, 180_000)
it('T14 prints the same selected document pages over HTTP and MCP [cap:DO-72] [cap:DO-73]', async () => {
  for (const over of [
    (who: Caller, origin: string) => overHttp(who, origin).caller,
    (who: Caller, origin: string) => overMcp(who, origin),
  ])
    expect(
      await exercise((origin) => (who) => actionClient((name, body) => over(who, origin).send(name, body))),
    ).toEqual(expected)
}, 180_000)
