import { Buffer } from 'node:buffer'
import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { OfficePackage, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { oldReport } from '../documents/old-report.ts'
import { openFiles, sent } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
const mainOf = async (client: OfficeActionClient, id: string): Promise<string> => {
  const answer = good(await client.act('download', { id, format: 'office' }))
  if (answer.url === undefined) throw Error('Missing DOCX address')
  const pack = OfficePackage.open(new Uint8Array(await (await fetch(answer.url)).arrayBuffer()))
  return textOfBytes(pack.bytes('word/document.xml') ?? new Uint8Array())
}
async function exercise(access: (origin: string) => Connect): Promise<readonly unknown[]> {
  const files = await openFiles()
  try {
    const { boss, acme, office, origin } = files,
      connect = access(origin),
      viewer = await agentOf(await joins(office, acme, 'viewer', 'viewer')),
      outsider = await agentOf((await company(office, 'outside')).boss),
      author = await agentOf(boss),
      owner = connect(author),
      macros = oldReport({}, [{ name: 'Macros', bytes: Buffer.alloc(0) }]),
      create = {
        in: acme.shared,
        type: 'document',
        title: 'Old report',
        from: await sent(boss, 'Old report.doc', macros),
        changeId: author.changeId(),
      } as const,
      answer = await owner.act('create', create)
    if (isRefusal(answer)) return [answer.refused]
    const id = idIn(answer),
      isSame = idIn(good(await owner.act('create', create))) === id
    const view = good(await owner.act('fetch', { id, what: 'outline' })),
      edits = [{ edit: 'replaceText', find: 'Closing words', replacement: 'Final words' }]
    good(
      await owner.act('edit', {
        id,
        request: view.request,
        seen: [view.seen],
        baseRevision: view.revision,
        changeId: author.changeId(),
        edits,
      }),
    )
    const full = await mainOf(owner, id),
      clean = await mainOf(connect(viewer), id)
    expect(full).toContain('Final words')
    expect(full).toMatch(/10%.*Words in a box/s)
    expect(clean).toContain('Final words')
    expect(clean).not.toMatch(/10%|Reviewer One/)
    const stranger = await connect(outsider).act('fetch', { id, what: 'outline' }),
      locked = await owner.act('create', {
        in: acme.shared,
        type: 'document',
        title: 'Locked',
        from: await sent(boss, 'Locked.doc', oldReport({ flags: 0x0100 })),
        changeId: author.changeId(),
      })
    return [
      answer.notes,
      isSame,
      isRefusal(stranger) ? stranger.refused : 'shown',
      isRefusal(locked) ? locked.refused : 'created',
    ]
  } finally {
    await files.close()
  }
}
const answers = [
  [
    'Left out of the conversion: macros',
    'This file has tracked changes. Pages show it as if all were accepted',
    'Track Changes is on in this file, but changes made here are saved without marks',
  ],
  true,
  'not_found',
  'invalid',
]
it('F01 T14 opens, edits and exports a Word 97 document through the installed SDK [cap:DO-68]', async () => {
  expect(await withInstalledClient(async (connect) => exercise(() => connect))).toEqual(answers)
}, 180_000)
it('F01 T14 opens the same Word 97 document over HTTP and MCP [cap:DO-68]', async () => {
  for (const over of [
    (who: Caller, origin: string) => overHttp(who, origin).caller,
    (who: Caller, origin: string) => overMcp(who, origin),
  ])
    expect(
      await exercise((origin) => (who) => actionClient((name, body) => over(who, origin).send(name, body))),
    ).toEqual(answers)
}, 180_000)
