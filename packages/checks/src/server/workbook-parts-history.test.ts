import { OfficePackage, packFiles, unpackFiles } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { cellsIn, given, openFiles, sent, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, good, idIn, listIn, numberIn, type Caller } from './test-office.ts'

const main = 'xl/workbook.xml',
  project = 'xl/vbaProject.bin',
  opaque = 'xl/customData/plugin.bin',
  code = 'application/vnd.ms-office.vbaProject',
  relation = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
  macros = Uint8Array.of(9, 0, 250, 3, 77),
  plugin = Uint8Array.of(1, 2, 3, 5, 8, 13)
const Tools = Schema.Struct({
  result: Schema.Struct({ tools: Schema.Array(giving({ name: Schema.String, inputSchema: Schema.Unknown })) }),
})
const Input = giving({ properties: giving({ format: giving({ enum: Schema.Array(Schema.String) }) }) })
const Hit = giving({ id: Schema.String })
function withParts(bytes: Uint8Array): Uint8Array {
  const pack = OfficePackage.open(bytes),
    book = pack.bytes(main)
  if (book === undefined) throw new Error('Missing workbook')
  pack.setBytes(main, book, 'application/vnd.ms-excel.sheet.macroEnabled.main+xml')
  pack.setBytes(project, macros, code)
  pack.relate(main, relation, project)
  pack.setBytes(opaque, plugin, 'application/octet-stream')
  pack.relate(main, 'urn:example:plugin', opaque)
  return pack.save()
}
const held = (bytes: Uint8Array) => {
  const pack = OfficePackage.open(bytes)
  return [pack.bytes(project), pack.contentType(project), pack.bytes(opaque), pack.contentType(main)]
}
async function basis(who: Caller, id: string) {
  const look = await who.do('fetch', { id, what: 'outline' })
  return { id, request: idIn(look, 'request'), seen: [idIn(look, 'seen')], baseRevision: numberIn(look) }
}
it('F05 T16 keeps macros and unknown parts through undo, redo and edits by two people during a pinned download [cap:SH-73] [cap:SH-77]', async () => {
  const files = await openFiles()
  try {
    const { acme, boss, mia, origin } = files,
      http = overHttp(await agentOf(boss), origin).caller,
      mcp = overMcp(await agentOf(mia), origin)
    const { tools } = Schema.decodeUnknownSync(Tools)((await askMcp(origin, mcp.key, 'tools/list')).json).result,
      formats = Schema.decodeUnknownSync(Input)(tools.find(({ name }) => name === 'download')?.inputSchema).properties
        .format.enum
    expect(formats).toEqual(expect.arrayContaining(['office', 'original']))
    const plain = await sheetWith(boss, 'Plan', [[21, '=A1*2', 5]], acme.shared),
      bytes = withParts(await given(boss, plain)),
      expected = [macros, code, plugin, 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'],
      id = idIn(
        await http.do('create', {
          type: 'spreadsheet',
          title: 'Forecast',
          in: acme.shared,
          from: await sent(boss, 'Forecast.xlsm', bytes),
          asNew: true,
        }),
      ),
      pinned = numberIn(await http.read(id)),
      before = await given(http, id, { revision: pinned })
    expect(held(before)).toEqual(expected)
    const both = [await basis(http, id), await basis(mcp, id)] as const
    const [first, second, during] = await Promise.all([
      http.send('edit', {
        ...both[0],
        changeId: http.changeId(),
        edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[30]] }],
      }),
      mcp.send('edit', {
        ...both[1],
        changeId: mcp.changeId(),
        edits: [{ edit: 'setCells', at: 'Sheet1!C1', values: [[6]] }],
      }),
      given(boss, id, { revision: pinned }),
    ])
    expect([good(first)['status'], good(second)['status']]).toEqual(['done', 'done'])
    expect(held(during)).toEqual(expected)
    expect(await cellsIn(boss, id, 'Sheet1!A1:C1', { revision: pinned })).toEqual([[21, 42, 5]])
    const readBack = async (file: Uint8Array) => {
      const copy = idIn(
        await boss.do('create', {
          type: 'spreadsheet',
          title: 'Checked',
          in: acme.shared,
          from: await sent(boss, 'Checked.xlsm', file),
          asNew: true,
        }),
      )
      return cellsIn(boss, copy, 'Sheet1!A1:C1')
    }
    expect(await readBack(during)).toEqual([[21, 42, 5]])
    const back = await http.do('undo', { of: [idIn(good(first), 'change')] })
    expect(await cellsIn(mcp, id, 'Sheet1!A1:C1')).toEqual([[21, 42, 6]])
    const undone = await given(http, id)
    expect(held(undone)).toEqual(expected)
    expect(await readBack(undone)).toEqual([[21, 42, 6]])
    await http.do('undo', { of: [idIn(back, 'change')] })
    const redone = await given(mcp, id)
    expect(held(redone)).toEqual(expected)
    expect(await readBack(redone)).toEqual([[30, 60, 6]])
  } finally {
    await files.close()
  }
}, 120_000)
it('F05 E03 refuses macro workbooks with missing or broken workbook data and creates no file [cap:SH-73] [cap:SH-77]', async () => {
  const files = await openFiles()
  try {
    const { acme, boss, origin } = files,
      http = overHttp(await agentOf(boss), origin).caller
    const plain = await sheetWith(boss, 'Plan', [[21, '=A1*2']], acme.shared),
      whole = withParts(await given(boss, plain)),
      parts = [...unpackFiles(whole)].map(([path, bytes]) => ({ path, bytes, squeeze: true }))
    const damaged = {
      'cut short': whole.subarray(0, Math.floor(whole.length * 0.6)),
      'no workbook part': packFiles(parts.filter(({ path }) => path !== main)),
      'broken workbook XML': packFiles(
        parts.map((part) => (part.path === main ? { ...part, bytes: part.bytes.subarray(0, 120) } : part)),
      ),
      'sheet XML cut short': packFiles(
        parts.map((part) =>
          part.path === 'xl/worksheets/sheet1.xml' ? { ...part, bytes: part.bytes.subarray(0, -40) } : part,
        ),
      ),
    }
    const all = async () => listIn(await boss.do('search', { query: 'Damaged' }), 'results', Hit).map((hit) => hit.id)
    for (const [why, bytes] of Object.entries(damaged)) {
      const reply = await http.send('create', {
        type: 'spreadsheet',
        title: 'Damaged',
        in: acme.shared,
        from: await sent(boss, 'Damaged.xlsm', bytes),
        asNew: true,
        changeId: http.changeId(),
      })
      expect(reply, why).toHaveProperty('refused')
      expect(reply, why).toHaveProperty('message', expect.stringMatching(/\w{4,}/))
      expect(reply, why).not.toHaveProperty('id')
    }
    expect(await all()).toEqual([])
    const sound = await http.do('create', {
      type: 'spreadsheet',
      title: 'Sound',
      in: acme.shared,
      from: await sent(boss, 'Sound.xlsm', whole),
      asNew: true,
    })
    expect(await cellsIn(http, idIn(sound), 'Sheet1!A1:B1')).toEqual([[21, 42]])
  } finally {
    await files.close()
  }
}, 120_000)
