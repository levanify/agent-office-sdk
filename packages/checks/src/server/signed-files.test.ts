import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { bytesOfText, isSigned, OfficePackage } from '@office/ooxml'
import { joinedTypes } from '@office/server'
import { bytesAt, sends, sharesWith } from '../access/marked-files.ts'
import { fontFolder, realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { changing, goesLive } from './live-person.ts'
import {
  agentOf,
  company,
  whomOf,
  good,
  idIn,
  joins,
  matching,
  saying,
  type Caller,
  type Company,
} from './test-office.ts'

const types = { spreadsheet: 'xlsx', deck: 'pptx', document: 'docx' } as const,
  all = ['spreadsheet', 'deck', 'document'] as const
type Type = (typeof all)[number]
const origin = 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin',
  signature = 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature'
function signed(bytes: Uint8Array): Uint8Array {
  const pack = OfficePackage.open(bytes)
  pack.setBytes(
    '_xmlsignatures/origin.sigs',
    new Uint8Array(),
    'application/vnd.openxmlformats-package.digital-signature-origin',
  )
  pack.setBytes(
    '_xmlsignatures/sig1.xml',
    bytesOfText('<Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>'),
    'application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml',
  )
  pack.relate('', origin, '_xmlsignatures/origin.sigs')
  pack.relate('_xmlsignatures/origin.sigs', signature, '_xmlsignatures/sig1.xml')
  return pack.save()
}
const begins: Readonly<Record<Type, Readonly<Record<string, unknown>>>> = {
  spreadsheet: { edit: 'setCells', at: 'Sheet1!A1', values: [['Price', '=TODAY()']] },
  deck: { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'First' },
  document: { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'First' }] },
}
const edits: Readonly<Record<Type, { readonly edit: string; readonly [field: string]: unknown }>> = {
  spreadsheet: { edit: 'setCells', at: 'Sheet1!A3', values: [['Later']] },
  deck: { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Later' },
  document: { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Later' }] },
}

describe('a file that was signed before it came here', () => {
  let its: RealOffice, acme: Company, agent: Caller
  beforeAll(async () => {
    its = await realOffice()
    acme = await company(its.office, 'acme')
    agent = await agentOf(acme.boss)
  }, 90_000)
  afterAll(async () => {
    await its.close()
  })
  const arrives = async (type: Type): Promise<{ readonly id: string; readonly bytes: Uint8Array }> => {
    const { boss } = acme,
      plain = idIn(await boss.do('create', { type, title: 'plain' }))
    await boss.edit(plain, [begins[type]])
    const bytes = signed(await bytesAt(await boss.do('download', { id: plain, format: 'office' })))
    return {
      id: idIn(
        await boss.do('create', {
          type,
          title: 'Contract',
          asNew: true,
          from: await sends(boss, `Contract.${types[type]}`, bytes),
        }),
      ),
      bytes,
    }
  }
  const opens = (id: string): Promise<Response> =>
    fetch(`${its.origin}/v1/files/${id}/snapshot`, { headers: acme.boss.shows })
  const office = async (who: Caller, id: string): Promise<Uint8Array> =>
    bytesAt(await who.do('download', { id, format: 'office' }))
  const history = async (id: string): Promise<string> =>
    JSON.stringify((await acme.boss.do('fetch', { id, what: 'history' }))['changes'])

  it.each(all)(
    'F10 gives a signed %s back as it came, to the byte, on every day until somebody changes it',
    async (type) => {
      const { id, bytes } = await arrives(type)
      expect(Buffer.compare(await office(acme.boss, id), bytes)).toBe(0)
      its.clock.passes(26 * 3_600_000)
      expect(await acme.boss.do('fetch', { id, what: 'outline' })).toMatchObject({ revision: 0 })
      expect(Buffer.compare(await office(acme.boss, id), bytes)).toBe(0)
    },
    90_000,
  )
  it.each(all)(
    'F10 asks a person before the first change of a signed %s, and the history says what it ended',
    async (type) => {
      const { id } = await arrives(type),
        asked = good(await agent.tryEdit(id, [edits[type]]))
      expect(asked).toMatchObject({ status: 'waiting_for_approval', approvalUrl: matching(/approve/) })
      expect(isSigned(await office(acme.boss, id))).toBe(true)
      good(await acme.boss.approve(asked))
      expect(await history(id)).toMatch(/ended the digital signature/)
      expect(isSigned(await office(acme.boss, id))).toBe(false)
      expect(await agent.tryEdit(id, [edits[type]])).toMatchObject({ status: 'done' })
      expect((await history(id)).match(/digital signature/g)).toHaveLength(1)
    },
    90_000,
  )
  it('F10 lets a person end the signature in the editor, and until then no typed change gets in', async () => {
    const { id } = await arrives('spreadsheet'),
      type = (await joinedTypes(fontFolder)).find((t) => t.name === 'spreadsheet'),
      boss = goesLive(its.office, acme.boss, id, 0),
      sent = await opens(id)
    if (type === undefined) throw new Error('There is no such file')
    const made = type
      .open(new Uint8Array(await sent.arrayBuffer()))
      .request(
        [edits.spreadsheet],
        {
          ids: { next: () => 'x1' },
          author: 'u_1',
          authorName: 'boss',
          now: new Date().toISOString(),
          upload: () => undefined,
          linked: () => undefined,
          source: () => undefined,
        },
        { now: '2026-12-19T09:00:00', fresh: 'no' },
      )
    if ('refusal' in made) throw new Error(made.refusal.message)
    expect(sent.headers.get('x-office-signed')).toBe('yes')
    await boss.next('welcome')
    boss.say(changing(1, 0, made.edits))
    expect(await boss.next('refused')).toMatchObject({
      turn: 1,
      refused: 'not_allowed',
      message: saying('digitally signed'),
    })
    const ends = { id, decisions: [{ item: 'signature', choice: 'end' }], changeId: acme.boss.changeId() }
    expect(await agent.send('decide', { ...ends, changeId: agent.changeId() })).toMatchObject({
      refused: 'not_allowed',
    })
    expect(await acme.boss.send('decide', ends)).toMatchObject({ status: 'done' })
    expect(await boss.next('changed')).toMatchObject({
      change: { revision: 1, says: saying('ended the digital signature') },
    })
    boss.say(changing(2, 1, made.edits))
    expect(await boss.next('changed')).toMatchObject({ change: { revision: 2 } })
    expect((await opens(id)).headers.get('x-office-signed')).toBeNull()
    boss.leave()
  }, 90_000)
  it('F10 asks nothing for a draft, and asks when it is merged', async () => {
    const { id } = await arrives('document'),
      made = good(await agent.tryEdit(id, [edits.document], { draft: 'new' })),
      draft = idIn(made, 'draft')
    expect(made).toMatchObject({ status: 'done' })
    expect(isSigned(await office(acme.boss, id))).toBe(true)
    expect(isSigned(await bytesAt(await acme.boss.do('download', { id, format: 'office', draft })))).toBe(false)
    expect(await acme.boss.do('merge', { id, draft, baseRevision: 0 })).toMatchObject({
      status: 'waiting_for_approval',
    })
  }, 90_000)
  it('F10 does not let a commenter end a signature, and a viewer and a copy never get one', async () => {
    const { id } = await arrives('document'),
      { boss } = acme,
      ben = await joins(its.office, acme, 'ben'),
      vic = await joins(its.office, acme, 'vic')
    await sharesWith(boss, id, whomOf(acme, 'ben'), 'commenter')
    await sharesWith(boss, id, whomOf(acme, 'vic'), 'viewer')
    expect(await ben.tryEdit(id, [{ edit: 'addComment', at: 'paragraph 1', text: 'Why?' }])).toMatchObject({
      refused: 'not_allowed',
      message: saying('digitally signed'),
    })
    expect(
      await ben.send('decide', { id, decisions: [{ item: 'signature', choice: 'end' }], changeId: ben.changeId() }),
    ).toMatchObject({ refused: 'not_allowed' })
    expect(isSigned(await office(vic, id))).toBe(false)
    const copy = idIn(await boss.do('create', { type: 'document', title: 'Copy', from: id }))
    expect(isSigned(await office(boss, copy))).toBe(false)
    expect(await boss.tryEdit(copy, [edits.document])).toMatchObject({ status: 'done' })
  }, 90_000)
})
