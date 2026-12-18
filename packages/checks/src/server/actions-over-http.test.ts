import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { refuse, type ActionName, type Refusal } from '@office/core'
import type { Office, Reply } from '@office/server'
import { Browser } from './browser.ts'
import { agentOf, Caller, company, emailOf, good, idIn, joins, listIn, makePlace, numberIn, openOffice, saying, type Company, type Place } from './test-office.ts'

const Refused = z.object({ error: z.object({ refused: z.string(), message: z.string() }) }), Body = z.record(z.string(), z.unknown())
const overHttp = (who: Caller, origin: string): { readonly caller: Caller; readonly status: () => number } => {
  const browser = new Browser(origin), last = { status: 0 }
  return { status: () => last.status, caller: new Caller(who.office, who.key, async (key, name, input) => {
    const page = await browser.post(`/v1/${name}`, input, { authorization: `Bearer ${key}` }), no = Refused.safeParse(page.json)
    last.status = page.status
    return no.success ? refuse(no.data.error.refused, no.data.error.message) : Body.parse(page.json)
  }) }
}
describe('the actions over HTTP', () => {
  let place: Place, office: Office, acme: Company, boss: Caller, ben: Caller, agent: Caller, status: { readonly boss: () => number; readonly ben: () => number; readonly agent: () => number }
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place), { port } = await first.listen({ port: 0 }), origin = `http://127.0.0.1:${port}`
    await first.close()
    office = openOffice(place, { origin })
    await office.listen({ port })
    acme = await company(office, 'acme')
    const [one, two, three] = [overHttp(acme.boss, origin), overHttp(await joins(office, acme, 'ben', 'editor'), origin), overHttp(await agentOf(acme.boss), origin)]
    boss = one.caller
    ben = two.caller
    agent = three.caller
    status = { boss: one.status, ben: two.status, agent: three.status }
  }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })
  const decideAll = async (who: Caller, id: string, draft: string, choice: string): Promise<void> => {
    for (const { item, choices } of listIn(await who.do('fetch', { id, what: 'draft', draft }), 'clashes', z.looseObject({ item: z.string(), choices: z.array(z.string()) }))) await who.do('decide', { id: draft, item, choice: choices.includes(choice) ? choice : choices[0] ?? choice })
  }

  it('T10 undoes a change, and the undo itself, and makes a draft when somebody has changed the same place since', async () => {
    const id = await boss.note('Undo', ['a'], acme.shared), change = idIn(await boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'b' } }]), 'change')
    const undone = await boss.do('undo', { of: [change] })
    expect([undone['status'], boss.status, await ben.lines(id)]).toEqual(['done', 200, ['a']])
    await boss.do('undo', { of: [idIn(undone, 'change')] })
    expect(await ben.lines(id)).toEqual(['b'])
    const number = idIn(await boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 5 } }]), 'change')
    await ben.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 6 } }])
    const clash = await boss.do('undo', { of: [number] })
    expect(clash).toMatchObject({ status: 'to_review', reviewUrl: saying('/review/') })
    expect(await ben.lines(id)).toEqual(['6'])
    expect(await boss.send('undo', { of: ['h_nothing'], changeId: boss.changeId() })).toMatchObject({ refused: 'invalid' })
    expect(status.boss()).toBe(400)
  })
  it('T08 goes back to an old version, and brings a deleted file back', async () => {
    const id = await boss.note('Restore', ['a'], acme.shared)
    await boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'b' } }])
    expect(await boss.do('restore', { id, revision: 1, baseRevision: 2 })).toMatchObject({ status: 'done', revision: 3 })
    expect(await ben.lines(id)).toEqual(['a'])
    expect(await boss.send('restore', { id, revision: 1, baseRevision: 2, changeId: boss.changeId() })).toMatchObject({ refused: 'changed_since' })
    expect(status.boss()).toBe(409)
    good(await boss.approve(await boss.send('delete', { id, changeId: boss.changeId() })))
    expect([await ben.send('fetch', { id, what: 'content' }), await boss.send('fetch', { id, what: 'content' })]).toMatchObject([{ refused: 'not_found' }, { refused: 'deleted' }])
    expect(status.boss()).toBe(410)
    good(await boss.send('restore', { id, baseRevision: numberIn(await boss.do('fetch', { id: acme.shared, what: 'items' })), changeId: boss.changeId() }))
    expect(await ben.lines(id)).toEqual(['a'])
  })
  it('G02 merges a draft, and asks about two different numbers first', async () => {
    const id = await boss.note('Merge', [1, 2], acme.shared), draft = idIn(await agent.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 10 } }], { draft: 'new' }), 'draft'), merge = () => agent.send('merge', { id, draft, baseRevision: 1, changeId: agent.changeId() })
    await ben.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 11 } }])
    expect(await merge()).toMatchObject({ status: 'needs_review', reviewUrl: saying(`/review/`) })
    await decideAll(ben, id, draft, 'draft')
    expect(await merge()).toMatchObject({ status: 'merged', revision: 3 })
    expect(await ben.lines(id)).toEqual(['10', '2'])
    expect(await merge()).toMatchObject({ refused: 'invalid' })
    expect(status.agent()).toBe(400)
  })
  it('P07 shares with a person after a yes on our own page, and takes it back at once', async () => {
    const id = await boss.note('Share', ['only mine']), give = { id, change: { kind: 'give', to: emailOf(acme, 'ben'), role: 'viewer' }, changeId: agent.changeId() }
    expect(await ben.send('fetch', { id, what: 'content' })).toMatchObject({ refused: 'not_found' })
    expect(status.ben()).toBe(404)
    const asked = await agent.do('share', give), approval = idIn(asked, 'approvalUrl').split('/').at(-1) ?? ''
    expect(asked).toMatchObject({ status: 'waiting_for_approval' })
    expect(await agent.send('decide', { id: approval, item: approval, choice: 'approve', changeId: agent.changeId() })).toMatchObject({ refused: 'not_allowed' })
    expect([agent.status, (await ben.send('fetch', { id, what: 'content' }))]).toMatchObject([403, { refused: 'not_found' }])
    await boss.do('decide', { id: approval, item: approval, choice: 'approve' })
    expect(await agent.do('share', give)).toMatchObject({ status: 'done' })
    expect(await ben.lines(id)).toEqual(['only mine'])
    expect(await ben.tryEdit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'x' } }])).toMatchObject({ refused: 'not_allowed' })
    const gone = await boss.send('share', { id, change: { kind: 'remove', from: emailOf(acme, 'ben') }, changeId: boss.changeId() })
    if (idIn(good(gone), 'status') === 'waiting_for_approval') good(await boss.approve(gone))
    expect(await ben.send('fetch', { id, what: 'content' })).toMatchObject({ refused: 'not_found' })
  })
})
