import { createServer, type IncomingMessage, type ServerResponse } from 'node:http'
import { text } from 'node:stream/consumers'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { cellsIn, given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { holderOf, numberIn, type Caller } from '../server/test-office.ts'
import { Site } from './site.ts'

const created = Schema.Struct({ id: Schema.String, revision: Schema.Finite })
const line = Schema.Struct({
  kind: Schema.String,
  text: Schema.optional(Schema.String),
  request: Schema.optional(Schema.String),
})

async function interrupted(after: string, cell: string) {
  const site = await Site.open()
  let owner: Caller,
    file = '',
    revision = -1
  const made: string[] = []
  const forward = async (request: IncomingMessage, response: ServerResponse): Promise<void> => {
    const path = request.url ?? '/',
      body = await text(request)
    const headers = new Headers({ 'content-type': 'application/json' })
    if (request.headers.authorization !== undefined) headers.set('authorization', request.headers.authorization)
    const answer = await fetch(site.address + path, {
      method: request.method ?? 'GET',
      headers,
      ...(body === '' ? {} : { body }),
    })
    const reply = await answer.text()
    if (path === '/v1/create' && answer.ok) {
      const { id } = Schema.decodeUnknownSync(created)(JSON.parse(reply))
      made.push(id)
      if (file === '') file = id
    }
    if (path === after && revision === -1)
      revision = numberIn(await owner.edit(file, [{ edit: 'setCells', at: cell, values: [[43]] }]))
    response.writeHead(answer.status, { 'content-type': 'application/json' }).end(reply)
  }
  const gateway = createServer((request, response) => {
    const report = (error: unknown): void => {
      response.destroy(error instanceof Error ? error : new Error(String(error)))
    }
    forward(request, response).catch(report)
  })
  try {
    await site.found()
    await new Promise<void>((ready) => {
      gateway.listen(0, '127.0.0.1', ready)
    })
    const { port } = Schema.decodeUnknownSync(Schema.Struct({ port: Schema.Finite }))(gateway.address())
    const book = {
      type: 'spreadsheet',
      title: 'Totals',
      rows: [
        ['Region', 'Sales'],
        ['North', 5],
        ['South', 8],
      ],
      chart: 'column',
    }
    const note = { type: 'document', title: 'Summary', paragraphs: [{ heading: false, text: 'Next steps' }] }
    const plan = JSON.stringify({ reply: 'Ready', files: [book, note] })
    const address = await site.chat(
      '',
      undefined,
      () =>
        Promise.resolve(
          Response.json({
            status: 'completed',
            output: [{ type: 'message', content: [{ type: 'output_text', text: plan }] }],
          }),
        ),
      'http://127.0.0.1:' + port,
    )
    const headers = { origin: address, 'content-type': 'application/json' }
    owner = holderOf(site.office, await (await fetch(address + '/office-token', { method: 'POST', headers })).text())
    const answer = await fetch(address + '/chat', {
      method: 'POST',
      headers,
      body: JSON.stringify({ text: 'Make a sales chart and summary' }),
    })
    const lines = (await answer.text())
      .trim()
      .split('\n')
      .map((entry) => Schema.decodeUnknownSync(line)(JSON.parse(entry)))
    expect(revision).toBe(1)
    for (const who of [overHttp(owner, site.address).caller, overMcp(await site.agentOfNia(), site.address)]) {
      expect(await cellsIn(who, file, cell)).toEqual([[43]])
      expect(numberIn(await who.read(file))).toBe(revision)
    }
    expect(made).toEqual([file])
    expect(lines.map((entry) => entry.kind)).toEqual(['request', 'error'])
    expect(lines[0]?.request).toBeTruthy()
    expect(OfficePackage.open(await given(owner, file)).paths.filter((path) => path.startsWith('xl/charts/'))).toEqual(
      [],
    )
    return lines[1]?.text
  } finally {
    gateway.closeAllConnections()
    await new Promise<void>((done) => {
      gateway.close(() => {
        done()
      })
    })
    await site.close()
  }
}

it('U01 preserves a value entered before chat reads its new chart workbook [cap:CHAT-CREATE] [cap:CHAT-CHART]', async () => {
  expect(await interrupted('/v1/create', 'Sheet1!B2')).toMatch(/new file changed/i)
}, 90_000)
it('U01 stops a new chart batch after an unrelated write between read and save [cap:CHAT-CREATE] [cap:CHAT-CHART]', async () => {
  expect(await interrupted('/v1/fetch', 'Sheet1!Z99')).toMatch(/new file changed/i)
}, 90_000)
