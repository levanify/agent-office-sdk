import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { cellsIn } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { holderOf, idIn, numberIn, whomOf, type Caller } from '../server/test-office.ts'
import { Site } from './site.ts'

const line = Schema.Struct({
  kind: Schema.String,
  text: Schema.optional(Schema.String),
  request: Schema.optional(Schema.String),
  place: Schema.optional(Schema.String),
})
const messages = Schema.Struct({
  input: Schema.Tuple([Schema.Struct({ content: Schema.String }), Schema.Struct({ content: Schema.String })]),
})
const sheet = "'Q1''s Plan'!"

describe('chat on mixed worksheet references', () => {
  let site: Site, address: string, user: Caller, answer: () => Promise<object>
  const requests: object[] = []
  beforeAll(async () => {
    site = await Site.open()
    await site.found()
    address = await site.chat('', undefined, async (request) => {
      requests.push(request)
      const text = JSON.stringify(await answer())
      return Response.json({
        status: 'completed',
        output: [{ type: 'message', content: [{ type: 'output_text', text }] }],
      })
    })
    user = holderOf(
      site.office,
      await (await fetch(address + '/office-token', { method: 'POST', headers: { origin: address } })).text(),
    )
  }, 90_000)
  afterAll(async () => {
    await site.close()
  })

  const workbook = async (owner: Caller) => {
    const file = idIn(await owner.do('create', { type: 'spreadsheet', title: 'Plan' }))
    const revision = numberIn(
      await owner.edit(file, [
        { edit: 'renameSheet', sheet: 'Sheet1', name: "Q1's Plan" },
        { edit: 'setCells', at: sheet + 'A2', values: [['Adjacent', 12, 15, 'Private']] },
      ]),
    )
    return { file, revision }
  }
  const ask = async (selection: object, mode: string, reply: () => Promise<object>) => {
    answer = reply
    const body = JSON.stringify({
      mode,
      text: mode === 'edit' ? 'Set the last value to 26' : 'What is selected?',
      selection,
    })
    const response = await fetch(address + '/chat', {
      method: 'POST',
      headers: { origin: address, 'content-type': 'application/json' },
      body,
    })
    return (await response.text())
      .trim()
      .split('\n')
      .map((entry) => Schema.decodeUnknownSync(line)(JSON.parse(entry)))
  }

  it('U05 reads just the fixed and mixed endpoints on a quoted sheet [cap:CHAT-INSPECT]', async () => {
    const target = await workbook(user),
      place = sheet + '$B$2:c$2'
    expect(await cellsIn(user, target.file, place)).toEqual([[12, 15]])
    const lines = await ask({ ...target, place }, 'read', () => Promise.resolve({ reply: 'Twelve and fifteen' }))
    expect(lines.map(({ kind }) => kind)).toEqual(['request', 'text'])
    const { input } = Schema.decodeUnknownSync(messages)(requests.at(-1))
    expect(
      Schema.decodeUnknownSync(Schema.Array(Schema.Struct({ value: Schema.Finite })))(JSON.parse(input[0].content)),
    ).toEqual([{ value: 12 }, { value: 15 }])
    expect(JSON.stringify(input)).not.toMatch(/Adjacent|Private|Plan/)
    expect(numberIn(await user.read(target.file))).toBe(target.revision)
  }, 60_000)

  it('U03 edits a reversed mixed range in reading order and undoes by request [cap:CHAT-EDIT]', async () => {
    const target = await workbook(user),
      place = sheet + '$C2:B$2'
    const http = overHttp(user, site.address).caller,
      mcp = overMcp(await site.agentOfNia(), site.address)
    expect(await cellsIn(http, target.file, place)).toEqual([[12, 15]])
    const lines = await ask({ ...target, place }, 'edit', () =>
      Promise.resolve({ reply: 'Proposed', changes: [{ index: 1, value: 26 }] }),
    )
    expect(lines.map(({ kind }) => kind)).toEqual(['request', 'file', 'text'])
    expect(lines[1]?.place).toBe(place)
    for (const who of [http, mcp])
      expect(await cellsIn(who, target.file, sheet + 'A2:D2')).toEqual([['Adjacent', 12, 26, 'Private']])
    await mcp.do('undo', { of: [Schema.decodeUnknownSync(Schema.String)(lines[0]?.request)] })
    expect(await cellsIn(http, target.file, sheet + 'A2:D2')).toEqual([['Adjacent', 12, 15, 'Private']])
  }, 60_000)

  it('U05 U03 withholds a reply and edit when sharing ends during inference [cap:CHAT-INSPECT] [cap:CHAT-EDIT]', async () => {
    const owner = site.acme.boss.on(site.office),
      to = whomOf(site.acme, 'Nia')
    for (const mode of ['read', 'edit']) {
      const target = await workbook(owner),
        selection = { ...target, place: sheet + 'B2' }
      const share = async (change: object) => {
        const request = await owner.do('share', { id: target.file, change })
        expect(request['status'] === 'waiting_for_approval' ? await owner.approve(request) : request).toMatchObject({
          status: 'done',
        })
      }
      await share({ kind: 'give', to, role: 'editor' })
      const count = requests.length
      const reply = async () => {
        await share({ kind: 'remove', from: to })
        return { reply: 'Withheld', ...(mode === 'edit' ? { changes: [{ index: 0, value: 26 }] } : {}) }
      }
      const lines = await ask(selection, mode, reply)
      expect(lines.map(({ kind }) => kind)).toEqual(['request', 'error'])
      expect(JSON.stringify(lines)).not.toContain('Withheld')
      expect((await ask(selection, mode, reply)).map(({ kind }) => kind)).toEqual(['error'])
      expect(requests).toHaveLength(count + 1)
      expect(await cellsIn(owner, target.file, selection.place)).toEqual([[12]])
      expect(numberIn(await owner.read(target.file))).toBe(target.revision)
    }
  }, 90_000)
})
