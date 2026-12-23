import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { readOffice } from '@office/doc'
import { textOfBytes, unpackFiles } from '@office/ooxml'
import { expect, it } from 'vitest'
import { exchangedDocument } from '../documents/exchanged-document.ts'
import { openFiles, sent } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
type Format = 'odt' | 'rtf' | 'html' | 'doc'
interface Taken {
  readonly bytes: Uint8Array
  readonly type: string
  readonly name: string
  readonly notes: string
}
const formats = ['odt', 'rtf', 'html', 'doc'] as const
const wordsIn: Readonly<Record<Format, (bytes: Uint8Array) => string>> = {
  odt: (bytes) => textOfBytes(unpackFiles(bytes).get('content.xml') ?? new Uint8Array()),
  rtf: textOfBytes,
  html: textOfBytes,
  doc: (bytes) => new TextDecoder('utf-16le').decode(bytes),
}
const types: Readonly<Record<Format, string>> = {
  odt: 'application/vnd.oasis.opendocument.text',
  rtf: 'application/rtf',
  html: 'text/html',
  doc: 'application/msword',
}
async function take(client: OfficeActionClient, id: string, format: Format): Promise<Taken> {
  const reply = await client.act('download', { id, format })
  expect(reply).toHaveProperty('status', 'ready')
  const answer = good(reply)
  if (answer.url === undefined) throw Error('Missing address of a copy')
  const file = await fetch(answer.url)
  return {
    bytes: new Uint8Array(await file.arrayBuffer()),
    type: file.headers.get('content-type')?.split(';')[0] ?? '',
    name: /filename\*=UTF-8''([^;]+)/.exec(file.headers.get('content-disposition') ?? '')?.[1] ?? '',
    notes: answer.notes?.join('\n') ?? '',
  }
}
async function exercise(access: (origin: string) => Connect): Promise<void> {
  const files = await openFiles()
  try {
    const { office, acme, boss, origin } = files,
      connect = access(origin),
      author = await agentOf(boss),
      owner = connect(author),
      viewer = connect(await agentOf(await joins(office, acme, 'viewer', 'viewer'))),
      outsider = connect(await agentOf((await company(office, 'outside')).boss)),
      id = idIn(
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
    await boss.edit(id, [{ edit: 'addComment', at: 'paragraph 1', text: 'Private remark' }])
    for (const format of formats) {
      const full = await take(owner, id, format),
        clean = await take(viewer, id, format)
      expect([full.type, full.name]).toEqual([types[format], `Exchange.${format}`])
      expect(wordsIn[format](clean.bytes)).toContain('Closing words')
      expect(wordsIn[format](clean.bytes)).not.toMatch(/Private remark|Reviewer One/)
      expect(clean.notes).not.toMatch(/comment/i)
      expect(wordsIn[format](full.bytes).includes('Private remark')).toBe(format === 'doc')
      expect(/Comments are left out/.test(full.notes)).toBe(format !== 'doc')
      expect(await owner.act('download', { id, format, place: 'paragraph 1' })).toHaveProperty('refused', 'invalid')
      expect(await outsider.act('download', { id, format })).toHaveProperty('refused', 'not_found')
    }
    const back = readOffice((await take(owner, id, 'doc')).bytes, 'Exchange.doc')
    expect(isRefusal(back)).toBe(false)
    const sheet = idIn(
      good(await owner.act('create', { type: 'spreadsheet', title: 'Grid', changeId: author.changeId() })),
    )
    for (const format of formats)
      expect(await owner.act('download', { id: sheet, format })).toMatchObject({
        refused: 'invalid',
        message: `Only a document can be downloaded as ${format.toUpperCase()}`,
      })
  } finally {
    await files.close()
  }
}
it('T14 F05 gives ODT, RTF, HTML and DOC copies of a document through the installed SDK [cap:DO-69] [cap:DO-70] [cap:DO-71]', async () => {
  expect(await withInstalledClient(async (connect) => exercise(() => connect))).toBeUndefined()
}, 180_000)
it('T14 F05 gives the same document copies over HTTP and MCP [cap:DO-69] [cap:DO-70] [cap:DO-71]', async () => {
  for (const over of [
    (who: Caller, origin: string) => overHttp(who, origin).caller,
    (who: Caller, origin: string) => overMcp(who, origin),
  ])
    expect(
      await exercise((origin) => (who) => actionClient((name, body) => over(who, origin).send(name, body))),
    ).toBeUndefined()
}, 180_000)
