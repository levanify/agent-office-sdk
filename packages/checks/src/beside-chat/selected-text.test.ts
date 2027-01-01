import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, importCopy, textsOf } from '../server/changed-in-office.ts'
import { holderOf, idIn, numberIn, type Caller } from '../server/test-office.ts'
import { Site } from './site.ts'

const part = Schema.Struct({ text: Schema.String, kind: Schema.String })
const selected = Schema.Struct({
  input: Schema.Tuple([Schema.Struct({ content: Schema.String }), Schema.Struct({ content: Schema.String })]),
})

describe('selected Office text', () => {
  let site: Site, owner: Caller, address: string, folder: string
  const inputs: object[] = []
  beforeAll(async () => {
    site = await Site.open()
    await site.found()
    address = await site.chat('', undefined, (input) => {
      inputs.push(input)
      const text = JSON.stringify({ reply: 'Revised', changes: [{ index: 0, value: 'Final outlook' }] })
      return Promise.resolve(
        Response.json({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text }] }] }),
      )
    })
    const token = await fetch(address + '/office-token', { method: 'POST', headers: { origin: address } })
    owner = holderOf(site.office, await token.text())
    folder = idIn(await owner.do('create', { type: 'folder', title: 'Returned' }))
  }, 90_000)
  afterAll(async () => {
    await site.close()
  })
  const revise = async (file: string, place: string) => {
    const revision = numberIn(await owner.read(file, { place })),
      index = inputs.length
    const body = JSON.stringify({
      text: 'Replace with Final outlook',
      mode: 'edit',
      selection: { file, place, revision },
    })
    const reply = await fetch(address + '/chat', {
      method: 'POST',
      headers: { origin: address, 'content-type': 'application/json' },
      body,
    })
    const lines = (await reply.text())
      .trim()
      .split('\n')
      .map((line) =>
        Schema.decodeUnknownSync(Schema.Struct({ kind: Schema.String, request: Schema.optional(Schema.String) }))(
          JSON.parse(line),
        ),
      )
    const input = Schema.decodeUnknownSync(selected)(inputs[index])
    expect(
      Schema.decodeUnknownSync(Schema.Array(Schema.Struct({ value: Schema.String })))(
        JSON.parse(input.input[0].content),
      ),
    ).toEqual([{ value: 'Draft outlook' }])
    expect(JSON.stringify(input.input)).not.toMatch(/Adjacent|Confidential/)
    expect(lines.map((line) => line.kind)).toEqual(['request', 'file', 'text'])
    return Schema.decodeUnknownSync(Schema.String)(lines[0]?.request)
  }

  it('U03 preserves numbered paragraphs and headings across chat edit, DOCX reopen and undo [cap:CHAT-EDIT]', async () => {
    const id = idIn(await owner.do('create', { type: 'document', title: 'Plan' }))
    await owner.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          { paragraph: 'Draft outlook', named: 'Heading 1' },
          { paragraph: 'Draft outlook' },
          { paragraph: 'Adjacent' },
        ],
      },
      { edit: 'setList', paragraphs: ['paragraph 1', 'paragraph 2', 'paragraph 3'], list: { numbers: '1.' } },
    ])
    const blocks = async (file: string) =>
      Schema.decodeUnknownSync(Schema.Array(part))((await owner.read(file))['text'])
    const initial = await blocks(id)
    expect(initial[0]?.kind).toMatch(/^heading 1, numbered /)
    expect(initial[1]?.kind).toMatch(/^list item /)
    for (const index of [1, 0]) {
      const request = await revise(id, 'paragraph ' + (index + 1))
      const expected = initial.map((entry, i) => (i === index ? { ...entry, text: 'Final outlook' } : entry))
      expect(await blocks(id)).toEqual(expected)
      const copy = await importCopy(owner, id, 'docx', await given(owner, id), folder)
      expect(await blocks(copy)).toEqual(expected)
      await owner.do('undo', { of: [request] })
      expect(await blocks(id)).toEqual(initial)
    }
  }, 60_000)

  it('U05 edits only the slide title and preserves private speaker notes on PPTX reopen [cap:CHAT-EDIT] [cap:CHAT-INSPECT]', async () => {
    const id = idIn(await owner.do('create', { type: 'deck', title: 'Overview' }))
    await owner.edit(id, [
      { edit: 'addSlide', where: 'end', layout: 'Title and Content', title: 'Draft outlook', texts: ['Adjacent body'] },
      { edit: 'setNotes', slide: 'Slide 1', text: 'Confidential' },
      { edit: 'addSlide', where: 'end', layout: 'Title Only', title: 'Adjacent slide' },
    ])
    const initial = await textsOf(owner, id)
    expect(initial).toEqual(['Draft outlook', 'Adjacent body', 'Confidential', 'Adjacent slide'])
    const request = await revise(id, 'Slide 1/Title 1')
    const copy = await importCopy(owner, id, 'pptx', await given(owner, id), folder)
    expect(await textsOf(owner, copy)).toEqual(['Final outlook', ...initial.slice(1)])
    await owner.do('undo', { of: [request] })
    expect(await textsOf(owner, id)).toEqual(initial)
  }, 60_000)
})
