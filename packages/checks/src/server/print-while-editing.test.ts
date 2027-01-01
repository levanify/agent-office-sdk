import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { pagesIn } from '../engines/read-pages.ts'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, good, idIn, numberIn, type Caller } from './test-office.ts'
import type { Reply } from '@office/server'

const Tools = Schema.Struct({
  result: Schema.Struct({ tools: Schema.Array(giving({ name: Schema.String, inputSchema: Schema.Unknown })) }),
})
const Input = giving({
  properties: giving({ format: giving({ enum: Schema.Array(Schema.String) }), place: Schema.Unknown }),
})
async function bytesOf(reply: Reply): Promise<Uint8Array> {
  const answer = await fetch(idIn(reply, 'url'))
  expect(answer.status).toBe(200)
  expect(answer.headers.get('content-type')).toMatch(/^application\/pdf/)
  return new Uint8Array(await answer.arrayBuffer())
}
const looks = (pdf: Uint8Array) => pagesIn(pdf).map(({ words, picture }) => ({ words, picture }))
const printed = (pdf: Uint8Array): readonly string[] =>
  pagesIn(pdf).flatMap((page) => page.words.map((word) => word.text))
async function basis(who: Caller, id: string) {
  const look = await who.do('fetch', { id, what: 'outline' })
  return { id, request: idIn(look, 'request'), seen: [idIn(look, 'seen')], baseRevision: numberIn(look) }
}
it('S16 T16 prints one whole version of a sheet while others edit it, repeats it exactly and refuses a wrong address [cap:SH-80]', async () => {
  const files = await openFiles()
  try {
    const { acme, boss, mia, origin } = files,
      http = overHttp(await agentOf(boss), origin).caller,
      mcp = overMcp(await agentOf(mia), origin)
    const { tools } = Schema.decodeUnknownSync(Tools)((await askMcp(origin, mcp.key, 'tools/list')).json).result,
      input = Schema.decodeUnknownSync(Input)(tools.find(({ name }) => name === 'download')?.inputSchema)
    expect(input.properties.format.enum).toContain('pdf')
    expect(input.properties.place).toBeDefined()

    const id = await sheetWith(boss, 'Report', [[1001, '=A1*2']], acme.shared),
      ask = { id, format: 'pdf' },
      start = await http.do('download', ask),
      revision = numberIn(start),
      first = await bytesOf(start)
    expect(printed(first)).toEqual(expect.arrayContaining(['1001', '2002']))
    const repeats = await Promise.all([http.do('download', ask), mcp.do('download', ask), http.do('download', ask)])
    for (const reply of repeats) {
      expect(numberIn(reply)).toBe(revision)
      expect(looks(await bytesOf(reply))).toEqual(looks(first))
    }

    for (const place of ['Nowhere!A1:B2', 'Sheet1!A1:', 'Sheet1!ZZZZ9']) {
      const refused = await mcp.send('download', { ...ask, place })
      expect(refused, place).toHaveProperty('refused')
      expect(refused, place).not.toHaveProperty('url')
    }
    expect(await http.send('download', { ...ask, revision: revision + 5 })).toHaveProperty('refused', 'invalid')
    expect(numberIn(await boss.read(id))).toBe(revision)

    const edits = [2001, 3001, 4001].map((value) => [{ edit: 'setCells', at: 'Sheet1!A1', values: [[value]] }])
    const versions = new Map([[revision, 1001]])
    const change = async (): Promise<void> => {
      for (const [i, edit] of edits.entries()) {
        const reply = good(await mcp.send('edit', { ...(await basis(mcp, id)), changeId: mcp.changeId(), edits: edit }))
        versions.set(numberIn(reply), 2001 + i * 1000)
      }
    }
    const [, ...during] = await Promise.all([
      change(),
      ...Array.from({ length: 4 }, () => http.do('download', ask)),
      http.do('download', { ...ask, revision }),
    ])
    for (const reply of during) {
      const input = versions.get(numberIn(reply))
      if (input === undefined) throw new Error('A page of an unknown version')
      const words = printed(await bytesOf(reply)),
        numbers = words.filter((word) => /^\d{4}$/.test(word)).map(Number)
      expect(numbers.toSorted((a, b) => a - b)).toEqual([input, input * 2])
    }
    expect(numberIn(during.at(-1) ?? {})).toBe(revision)
    expect(looks(await bytesOf(await http.do('download', { ...ask, revision })))).toEqual(looks(first))
    expect(printed(await bytesOf(await mcp.do('download', ask)))).toEqual(expect.arrayContaining(['4001', '8002']))
  } finally {
    await files.close()
  }
}, 120_000)
