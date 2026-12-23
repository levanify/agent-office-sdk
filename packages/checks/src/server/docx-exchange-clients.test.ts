import { actionClient, type OfficeActionClient } from '@office/core'
import { OfficePackage, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { exchangedDocument, unknownPart } from '../documents/exchanged-document.ts'
import { openFiles, sent } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

const relations = 'word/_rels/document.xml.rels'
const partsOf = (bytes: Uint8Array): ReadonlyMap<string, string> => {
  const pack = OfficePackage.open(bytes)
  return new Map(
    pack.paths.map((path) => [
      path,
      path === relations
        ? pack
            .relations('word/document.xml')
            .map((r) => `${r.id} ${r.type} ${r.target} ${String(r.external)}`)
            .sort()
            .join('\n')
        : textOfBytes(pack.bytes(path) ?? new Uint8Array()),
    ]),
  )
}
const fetched = async (url: string | undefined): Promise<Uint8Array> => {
  if (url === undefined) throw Error('Missing DOCX address')
  return new Uint8Array(await (await fetch(url)).arrayBuffer())
}
const changedParts = ['word/document.xml']
type Connect = (who: Caller) => OfficeActionClient
const differenceIn = (path: string, wanted: string, got: string): readonly string[] => {
  if (wanted === got) return []
  let at = 0
  while (wanted.charAt(at) === got.charAt(at)) at++
  return [
    `${path} at ${at} of ${wanted.length} and ${got.length}: ${wanted.slice(at - 60, at + 60)} | ${got.slice(at - 60, at + 60)}`,
  ]
}
async function exercise(access: (origin: string) => Connect): Promise<readonly string[]> {
  const files = await openFiles()
  try {
    const { office, acme, boss, origin } = files,
      connect = access(origin),
      author = await agentOf(boss),
      owner = connect(author),
      watcher = connect(await agentOf(await joins(office, acme, 'viewer', 'viewer'))),
      outsider = connect(await agentOf((await company(office, 'outside')).boss)),
      original = partsOf(exchangedDocument())
    const id = idIn(
      good(
        await owner.act('create', {
          type: 'document',
          title: 'Exchange',
          in: acme.shared,
          from: await sent(boss, 'Exchange.docx', exchangedDocument()),
          changeId: author.changeId(),
        }),
      ),
    )
    const view = good(await owner.act('fetch', { id, what: 'outline' })),
      edit = {
        id,
        request: view.request,
        seen: [view.seen],
        baseRevision: view.revision,
        changeId: author.changeId(),
        edits: [{ edit: 'replaceText', find: 'Closing words', replacement: 'Final words' }],
      },
      changed = good(await owner.act('edit', edit))
    expect(good(await owner.act('edit', edit)).revision).toBe(changed.revision)
    const ask = { id, format: 'office' } as const,
      saved = await fetched(good(await owner.act('download', ask)).url),
      parts = partsOf(saved)
    const differences = [...original].flatMap(([path, text]) =>
      path.startsWith('word/')
        ? differenceIn(
            path,
            path === 'word/document.xml' ? text.replace('Closing words', 'Final words') : text,
            parts.get(path) ?? '',
          )
        : [],
    )
    expect(differences).toEqual([])
    expect(parts.get(unknownPart)).toBe('kept as it came')
    const again = idIn(
        good(
          await owner.act('create', {
            type: 'document',
            title: 'Exchange again',
            in: acme.shared,
            from: await sent(boss, 'Exchange again.docx', saved),
            asNew: true,
            changeId: author.changeId(),
          }),
        ),
      ),
      textOf = async (file: string) =>
        good(await owner.act('fetch', { id: file, what: 'content' })).text?.map((t) => t.text)
    expect(await textOf(again)).toEqual(await textOf(id))
    const clean = partsOf(await fetched(good(await watcher.act('download', ask)).url)).get('word/document.xml') ?? ''
    expect(clean).toContain('Final words')
    expect(clean).not.toMatch(/Reviewer One|10%/)
    expect(clean).toMatch(/w:gridSpan w:val="2"/)
    expect(clean).toMatch(/w:orient="landscape"/)
    expect(await outsider.act('download', ask)).toHaveProperty('refused', 'not_found')
    return [...original].flatMap(([path, text]) => (path.startsWith('word/') && parts.get(path) !== text ? [path] : []))
  } finally {
    await files.close()
  }
}
it('T14 F02 F05 keeps sections, tables, fields, numbering, revisions and relationships of a DOCX through the installed SDK [cap:DO-67]', async () => {
  expect(await withInstalledClient(async (connect) => exercise(() => connect))).toEqual(changedParts)
}, 180_000)
it('T14 F02 F05 keeps the same DOCX content through an edit over HTTP and MCP [cap:DO-67]', async () => {
  for (const over of [
    (who: Caller, origin: string) => overHttp(who, origin).caller,
    (who: Caller, origin: string) => overMcp(who, origin),
  ])
    expect(
      await exercise((origin) => (who) => actionClient((name, body) => over(who, origin).send(name, body))),
    ).toEqual(changedParts)
}, 180_000)
