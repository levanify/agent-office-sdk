import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { agentOf, company, idIn, joins, makePlace, numberIn, openOffice, type Company, type Place } from '../server/test-office.ts'

describe('a draft that rests on a number of a secret file', () => {
  let place: Place, office: Office, acme: Company
  beforeAll(async () => { place = await makePlace(); office = openOffice(place); acme = await company(office, 'acme') }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })
  it.each(['changed', 'deleted'])('P04 P06 shows the one who reviews it nothing of the secret file, after a line of it was %s', async (how) => {
    const { boss, shared } = acme, secret = await boss.note('Plum secret', [424_242, 'plumword']), open = await boss.note('Open to all', ['x'], shared), otto = await joins(office, acme, `otto${how}`, 'editor'), agent = await agentOf(boss)
    const look = await agent.read(secret), request = idIn(look, 'request'), other = await agent.do('fetch', { id: open, what: 'content', request, seen: [idIn(look, 'seen')] })
    const edits = [{ edit: 'setLine', at: 'L1', to: { text: 'grew' } }]
    const draft = idIn(await agent.do('edit', { id: open, draft: 'new', request, seen: [idIn(other, 'seen')], baseRevision: numberIn(other), edits }), 'draft')
    await boss.edit(secret, [how === 'changed' ? { edit: 'setLine', at: 'L1', to: { number: 535_353 } } : { edit: 'deleteLine', at: 'L1' }])
    const items = (who = otto): Promise<unknown> => who.send('fetch', { id: open, what: 'draft', draft }), merge = (who = otto): Promise<unknown> => who.send('merge', { id: open, draft, baseRevision: 1, changeId: who.changeId() })
    expect(JSON.stringify([await merge(boss), await items(boss)])).toContain(how === 'changed' ? '535353' : 'was deleted')
    const shown = JSON.stringify([await items(), await merge(), await items(), await otto.send('fetch', { id: open, what: 'draft', draft }), await otto.send('fetch', { id: open, what: 'content', draft }), await otto.send('fetch', { id: open, what: 'history' }), await otto.send('open', { id: open, draft })])
    expect(shown).toContain('needs_review')
    for (const word of ['424242', '535353', '535,353', 'plumword', 'Plum', secret]) expect([word, shown.includes(word)]).toEqual([word, false])
  }, 60_000)
})
