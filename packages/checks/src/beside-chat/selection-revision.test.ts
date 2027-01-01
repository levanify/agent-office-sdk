import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { cellsIn, given, importCopy, textsOf } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { company, holderOf, idIn, numberIn, type Caller } from '../server/test-office.ts'
import { Site } from './site.ts'

const Line = Schema.Struct({
  kind: Schema.String,
  text: Schema.optional(Schema.String),
  id: Schema.optional(Schema.String),
  request: Schema.optional(Schema.String),
  place: Schema.optional(Schema.String),
  type: Schema.optional(Schema.String),
})
const selected = Schema.Struct({
  input: Schema.Tuple([Schema.Struct({ content: Schema.String }), Schema.Struct({ content: Schema.String })]),
  model: Schema.Literal('gpt-6.2-sol'),
  store: Schema.Literal(false),
})

async function workbook(who: Caller) {
  const file = idIn(await who.do('create', { type: 'spreadsheet', title: 'Forecast' }))
  const revision = numberIn(await who.edit(file, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[17, 823]] }]))
  return { file, place: 'Sheet1!A1', revision }
}

describe('selection access through the chat endpoint', () => {
  let site: Site, address: string, boss: Caller, respond: (request: object) => Promise<object>
  beforeAll(async () => {
    site = await Site.open()
    await site.found()
    address = await site.chat('', undefined, async (request) =>
      Response.json({
        status: 'completed',
        output: [{ type: 'message', content: [{ type: 'output_text', text: JSON.stringify(await respond(request)) }] }],
      }),
    )
    const token = await fetch(address + '/office-token', { method: 'POST', headers: { origin: address } })
    boss = holderOf(site.office, await token.text())
  }, 120_000)
  afterAll(async () => {
    await site.close()
  })

  const ask = async (body: object, provider: (request: object) => Promise<object>) => {
    respond = provider
    const answer = await fetch(address + '/chat', {
      method: 'POST',
      headers: { origin: address, 'content-type': 'application/json' },
      body: JSON.stringify(body),
    })
    expect(answer.status).toBe(200)
    return (await answer.text())
      .trim()
      .split('\n')
      .map((line) => Schema.decodeUnknownSync(Line)(JSON.parse(line)))
  }

  it('U05 withholds stale text from the chat stream when the selected value changes during inference [cap:CHAT-INSPECT]', async () => {
    const selection = await workbook(boss),
      inputs: object[] = []
    const lines = await ask({ text: 'What is selected?', selection, mode: 'read' }, async (input) => {
      inputs.push(input)
      await boss.edit(selection.file, [{ edit: 'setCells', at: selection.place, values: [[21]] }])
      return { reply: 'Seventeen' }
    })
    const data = Schema.decodeUnknownSync(selected)(inputs[0])
    expect(
      Schema.decodeUnknownSync(Schema.Array(Schema.Struct({ value: Schema.Finite })))(
        JSON.parse(data.input[0].content),
      ),
    ).toEqual([{ value: 17 }])
    expect(JSON.stringify(data.input)).not.toContain('823')
    expect(lines.map((line) => line.kind)).toEqual(['request', 'error'])
    expect(lines.at(-1)?.text).toContain('The file changed')
    expect(await boss.read(selection.file, { place: 'Sheet1!A1:B1' })).toMatchObject({
      revision: selection.revision + 1,
      cells: [[{ value: 21 }, { value: 823 }]],
    })
  }, 60_000)

  it('U03 refuses a stale chat proposal after an unrelated write during inference [cap:CHAT-EDIT]', async () => {
    const selection = await workbook(boss)
    const lines = await ask({ text: 'Set this to 99', selection, mode: 'edit' }, async () => {
      await boss.edit(selection.file, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[35]] }])
      return { reply: 'Replace', changes: [{ index: 0, value: 99 }] }
    })
    expect(lines.map((line) => line.kind)).toEqual(['request', 'error'])
    expect(lines.at(-1)?.text).toContain('The file changed')
    expect(await boss.read(selection.file, { place: 'Sheet1!A1:B1' })).toMatchObject({
      revision: selection.revision + 1,
      cells: [[{ value: 17 }, { value: 35 }]],
    })
  }, 60_000)

  it('U04 reopens three chat files and undoes the shared request [cap:CHAT-CREATE]', async () => {
    const lines = await ask({ text: 'Create a workbook, note and deck' }, () =>
      Promise.resolve({
        reply: 'Done',
        files: [
          {
            type: 'spreadsheet',
            title: 'Totals',
            rows: [
              ['Base', 'Double'],
              [9, '=A2*2'],
            ],
          },
          { type: 'document', title: 'Overview', paragraphs: [{ heading: false, text: 'Approved' }] },
          { type: 'deck', title: 'Report', slides: [{ title: 'Forecast', body: 'Next quarter' }] },
        ],
      }),
    )
    const cards = lines.filter((line) => line.kind === 'file')
    expect(cards.map((line) => line.type)).toEqual(['spreadsheet', 'document', 'deck'])
    const [book, memo, deck] = Schema.decodeUnknownSync(Schema.Tuple([Schema.String, Schema.String, Schema.String]))(
      cards.map((line) => line.id),
    )
    expect(new Set([book, memo, deck]).size).toBe(3)
    const destination = idIn(await boss.do('create', { type: 'folder', title: 'Copies' }))
    const copy = async (id: string, kind: 'xlsx' | 'docx' | 'pptx') =>
      importCopy(boss, id, kind, await given(boss, id), destination)
    expect(await cellsIn(boss, await copy(book, 'xlsx'), 'Sheet1!A2:B2')).toEqual([[9, 18]])
    expect(await textsOf(boss, await copy(memo, 'docx'))).toContain('Approved')
    expect(await textsOf(boss, await copy(deck, 'pptx'))).toContain('Next quarter')
    const request = Schema.decodeUnknownSync(Schema.String)(lines.find((line) => line.kind === 'request')?.request)
    const pending = await boss.do('undo', { of: [request] })
    expect(pending).toMatchObject({ status: 'waiting_for_approval' })
    expect(await boss.approve(pending)).toMatchObject({ status: 'done' })
    for (const id of [book, memo, deck])
      expect(await boss.tryEdit(id, [{ edit: 'rename', title: 'Archived' }])).toMatchObject({ refused: 'deleted' })
  }, 120_000)

  it('U03 saves one selected cell, reopens it and retries undo across HTTP and MCP [cap:CHAT-EDIT]', async () => {
    const selection = await workbook(boss),
      { file: id } = selection
    const agent = await site.agentOfNia(),
      http = overHttp(agent, site.address).caller,
      mcp = overMcp(agent, site.address)
    const lines = await ask({ selection, mode: 'edit', text: 'Use 29' }, () =>
      Promise.resolve({ reply: 'Updated', changes: [{ index: 0, value: 29 }] }),
    )
    const request = Schema.decodeUnknownSync(Schema.String)(lines.find((line) => line.kind === 'request')?.request)
    expect(lines).toContainEqual(expect.objectContaining({ kind: 'file', id, place: selection.place }))
    const read = { id, what: 'history', limit: 1 }
    for (const who of [http, mcp]) {
      expect(await cellsIn(who, id, 'Sheet1!A1:B1')).toEqual([[29, 823]])
      expect(await who.do('fetch', read)).toMatchObject({
        changes: [{ via: 'agent', request, revision: selection.revision + 1 }],
      })
    }
    const destination = idIn(await boss.do('create', { type: 'folder', title: 'Snapshots' }))
    const copy = await importCopy(boss, id, 'xlsx', await given(boss, id), destination)
    const undo = { of: [request], changeId: http.changeId() }
    const change = idIn(await http.do('undo', undo), 'change')
    expect(await mcp.do('undo', undo)).toMatchObject({ status: 'done', change })
    expect(await cellsIn(mcp, id, 'Sheet1!A1:B1')).toEqual([[17, 823]])
    expect(await cellsIn(http, copy, 'Sheet1!A1:B1')).toEqual([[29, 823]])
    await mcp.do('undo', { of: [change] })
    expect(await cellsIn(http, id, 'Sheet1!A1:B1')).toEqual([[29, 823]])
  }, 90_000)

  it('U05 keeps stale and foreign selections out of provider input [cap:CHAT-INSPECT]', async () => {
    const selection = await workbook(boss),
      requests: object[] = []
    const foreign = await workbook((await company(site.office, 'elsewhere')).boss)
    const read = (target: typeof selection) =>
      ask({ selection: target, mode: 'read', text: 'Value?' }, (input) => {
        requests.push(input)
        return Promise.resolve({ reply: 'Seventeen' })
      })
    expect((await read({ ...selection, revision: 0 })).at(-1)?.kind).toBe('error')
    expect((await read(foreign)).map((line) => line.kind)).toEqual(['error'])
    expect(requests).toHaveLength(0)
    expect((await read(selection)).at(-1)).toEqual({ kind: 'text', text: 'Seventeen' })
    expect(requests).toHaveLength(1)
    expect(numberIn(await boss.read(selection.file))).toBe(selection.revision)
  }, 60_000)
})
