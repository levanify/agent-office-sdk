import { createServer, type IncomingMessage, type ServerResponse } from 'node:http'
import { text } from 'node:stream/consumers'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { cellsIn } from '../server/changed-in-office.ts'
import { holderOf, idIn, numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('T03 rejects a selection proposal when another cell changes just before HTTP save [cap:CHAT-EDIT]', async () => {
  const site = await Site.open()
  const writes: unknown[] = []
  let beforeSave: () => Promise<void>
  const forward = async (request: IncomingMessage, response: ServerResponse): Promise<void> => {
    const path = request.url ?? '/',
      body = await text(request)
    if (path === '/v1/edit') {
      writes.push(Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(body)))
      await beforeSave()
    }
    const headers = new Headers({ 'content-type': 'application/json' })
    if (request.headers.authorization !== undefined) headers.set('authorization', request.headers.authorization)
    const answer = await fetch(site.address + path, {
      method: request.method ?? 'GET',
      headers,
      ...(body === '' ? {} : { body }),
    })
    response.writeHead(answer.status, { 'content-type': 'application/json' }).end(await answer.text())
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
    const proposed = JSON.stringify({ reply: 'Replace', changes: [{ index: 0, value: 99 }] })
    const address = await site.chat(
      '',
      undefined,
      () =>
        Promise.resolve(
          Response.json({
            status: 'completed',
            output: [{ type: 'message', content: [{ type: 'output_text', text: proposed }] }],
          }),
        ),
      'http://127.0.0.1:' + port,
    )
    const headers = { origin: address, 'content-type': 'application/json' }
    const owner = holderOf(
      site.office,
      await (await fetch(address + '/office-token', { method: 'POST', headers })).text(),
    )
    const file = idIn(await owner.do('create', { type: 'spreadsheet', title: 'Interleaved' }))
    const revision = numberIn(await owner.edit(file, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[17, 20]] }]))
    beforeSave = async () => {
      await owner.edit(file, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[35]] }])
    }
    const body = JSON.stringify({ mode: 'edit', selection: { file, place: 'Sheet1!A1', revision }, text: 'Use 99' })
    const answer = await fetch(address + '/chat', { method: 'POST', headers, body })
    const lines = (await answer.text())
      .trim()
      .split('\n')
      .map((line) =>
        Schema.decodeUnknownSync(Schema.Struct({ kind: Schema.String, text: Schema.optional(Schema.String) }))(
          JSON.parse(line),
        ),
      )
    expect(writes).toHaveLength(1)
    expect(await cellsIn(owner, file, 'Sheet1!A1:B1')).toEqual([[17, 35]])
    expect(writes).toMatchObject([{ baseRevision: revision, exactRevision: true }])
    expect(lines.map((line) => line.kind)).toEqual(['request', 'error'])
    expect(lines.at(-1)?.text).toContain('The file changed')
    expect(numberIn(await owner.read(file))).toBe(revision + 1)
  } finally {
    gateway.closeAllConnections()
    await new Promise<void>((done) => {
      gateway.close(() => {
        done()
      })
    })
    await site.close()
  }
}, 90_000)
