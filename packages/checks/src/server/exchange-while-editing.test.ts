import { textOfBytes, unpackFiles } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { oldWorkbook } from '../engines/old-workbook.ts'
import { cellsIn, given, openFiles, sent, sheetWith, type Files } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

const Tools = Schema.Struct({
  result: Schema.Struct({
    tools: Schema.Array(giving({ name: Schema.String, description: Schema.String, inputSchema: Schema.Unknown })),
  }),
})
const Input = giving({
  properties: giving({ format: giving({ enum: Schema.Array(Schema.String) }) }),
})
async function offered(files: Files, who: Caller) {
  const { tools } = Schema.decodeUnknownSync(Tools)((await askMcp(files.origin, who.key, 'tools/list')).json).result,
    tool = tools.find(({ name }) => name === 'download')
  return { says: tool?.description ?? '', format: Schema.decodeUnknownSync(Input)(tool?.inputSchema).properties.format }
}
interface Kind {
  readonly format: 'xls' | 'ods' | 'csv' | 'tsv'
  readonly names: RegExp
  readonly live: boolean
  readonly read: (bytes: Uint8Array) => readonly unknown[]
}
const plain =
    (between: string) =>
    (bytes: Uint8Array): readonly unknown[] =>
      new TextDecoder().decode(bytes).trim().split(between).map(Number),
  older = (bytes: Uint8Array): readonly unknown[] => [oldWorkbook(bytes)?.sheets[0]?.results.get('1/3')],
  open = (bytes: Uint8Array): readonly unknown[] =>
    [...textOfBytes(unpackFiles(bytes).get('content.xml') ?? new Uint8Array()).matchAll(/office:value="([^"]+)"/g)].map(
      (found) => Number(found[1]),
    )
async function editedByTwo(files: Files, kind: Kind) {
  const { acme, boss, mia, origin, office } = files,
    third = await joins(office, acme, 'theo', 'editor')
  const mine = overHttp(await agentOf(boss), origin).caller,
    hers = overMcp(await agentOf(mia), origin),
    his = await agentOf(third)
  const tool = await offered(files, his)
  expect(tool.format.enum).toContain(kind.format)
  expect(tool.says).toMatch(kind.names)

  const source = await sheetWith(boss, 'Invoice', [[5, 6, '=A1*B1']], acme.shared),
    from = await sent(boss, `Invoice.${kind.format}`, await given(boss, source, { format: kind.format })),
    id = idIn(await mine.do('create', { type: 'spreadsheet', title: 'Opened', in: acme.shared, from, asNew: true })),
    pinned = numberIn(await mine.read(id)),
    whole = { format: kind.format, revision: pinned }
  expect(await cellsIn(hers, id, 'Sheet1!A1:C1')).toEqual([[5, 6, 30]])
  const original = await given(his, id, whole)
  expect(kind.read(original)).toContain(30)

  const basis = async (who: Caller) => {
    const look = await who.do('fetch', { id, what: 'outline' })
    return { id, request: idIn(look, 'request'), seen: [idIn(look, 'seen')], baseRevision: numberIn(look) }
  }
  const bases = [await basis(mine), await basis(hers)] as const
  expect(bases[0].baseRevision).toBe(bases[1].baseRevision)
  const set = (at: string, value: number) => [{ edit: 'setCells', at, values: [[value]] }]
  const [first, second, during] = await Promise.all([
    mine.send('edit', { ...bases[0], changeId: mine.changeId(), edits: set('Sheet1!A1', 7) }),
    hers.send('edit', { ...bases[1], changeId: hers.changeId(), edits: set('Sheet1!B1', 8) }),
    given(his, id, whole),
  ])
  expect([good(first)['status'], good(second)['status']]).toEqual(['done', 'done'])
  expect(during).toEqual(original)
  expect(await given(his, id, whole)).toEqual(original)

  const product = kind.live ? 56 : 30
  expect(await cellsIn(his, id, 'Sheet1!A1:C1')).toEqual([[7, 8, product]])
  const latest = await given(his, id, { format: kind.format })
  expect(kind.read(latest)).toContain(product)
  expect(latest).not.toEqual(original)
  const again = await sent(boss, `Again.${kind.format}`, latest),
    copy = idIn(
      await mine.do('create', { type: 'spreadsheet', title: 'Again', in: acme.shared, from: again, asNew: true }),
    )
  return (await cellsIn(hers, copy, 'Sheet1!A1:C1')).flat()
}
async function reopened(kind: Kind) {
  const files = await openFiles()
  try {
    return await editedByTwo(files, kind)
  } finally {
    await files.close()
  }
}

it('T14 T16 F02 keeps both edits to an opened XLS file while a third person downloads the version before them [cap:SH-74] [cap:SH-75]', async () => {
  expect(await reopened({ format: 'xls', names: /XLS\b/, live: true, read: older })).toEqual([7, 8, 56])
}, 120_000)
it('T14 T16 F02 keeps both edits to an opened ODS file while a third person downloads the version before them [cap:SH-79]', async () => {
  expect(await reopened({ format: 'ods', names: /ODS\b/, live: true, read: open })).toEqual([7, 8, 56])
}, 120_000)
it('T14 T16 F02 keeps both edits to an opened CSV or TSV file while a third person downloads the version before them [cap:SH-76]', async () => {
  expect(await reopened({ format: 'csv', names: /CSV\b/, live: false, read: plain(',') })).toEqual([7, 8, 30])
  expect(await reopened({ format: 'tsv', names: /TSV\b/, live: false, read: plain('\t') })).toEqual([7, 8, 30])
}, 120_000)
