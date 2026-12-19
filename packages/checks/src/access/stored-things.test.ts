import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { isRefusal, type Refusal } from '@office/core'
import type { Licence, Reply } from '@office/server'
import { Browser, type Page } from '../server/browser.ts'
import { agentOf, company, good, idIn, joins, numberIn, saying, type Caller, type Company } from '../server/test-office.ts'
import { filing, idOf, sends, sharesWith, takesFrom } from './marked-files.ts'
import { realOffice, type RealOffice } from './office-with-real-files.ts'

const day = 86_400_000, cell = (at: string, value: string | number) => [{ edit: 'setCells', at: `Sheet1!${at}`, values: [[value]] }]
describe('things that are kept and used later', () => {
  const licence: Licence = { id: 'l1', customer: 'Harbour Lane', issued: new Date().toISOString(), lastDay: new Date(Date.now() + 5 * day).toISOString().slice(0, 10) }
  let real: RealOffice, acme: Company, boss: Caller, ben: Caller
  beforeAll(async () => {
    real = await realOffice({ licence })
    acme = await company(real.office, 'harbour')
    boss = acme.boss
    ben = await joins(real.office, acme, 'ben')
  }, 300_000)
  afterAll(() => real.close())
  const book = async (): Promise<string> => {
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Forecast' }))
    await boss.edit(id, cell('B2', 60))
    await sharesWith(boss, id, await idOf(ben), 'editor')
    return id
  }
  const source = (who: Caller, id: string): Promise<Page> => new Browser(real.origin).get(`/v1/sources/${id}`, { authorization: `Bearer ${who.key}` })
  const isOpen = async (who: Caller, id: string): Promise<boolean> => (await source(who, id)).status === 200
  const cites = (upload: string, at = 'Sheet1!C2') => [{ edit: 'citeSource', at, upload, quote: '60', page: 1 }]
  const inReview = async (id: string): Promise<string> => {
    const draft = idIn(await boss.edit(id, cell('B2', 61), { draft: 'new' }), 'draft')
    await ben.edit(id, cell('B2', 62))
    expect(await boss.do('merge', { id, draft, baseRevision: numberIn(await boss.read(id)) })).toMatchObject({ status: 'needs_review' })
    return draft
  }
  const again = (who: Caller, id: string, draft: string, edits: readonly Readonly<Record<string, unknown>>[]): Promise<Reply> => who.do('fetch', { id, what: 'outline', draft }).then((look) => who.do('edit', { id, draft, baseRevision: numberIn(look), request: idIn(look, 'request'), seen: [idIn(look, 'seen')], edits }))
  const approvalOf = (asked: Reply | Refusal): string => idIn(good(asked), 'approvalUrl').split('/').at(-1) ?? ''

  it('L09 opens a filing that a private draft cites for nobody but its author, for editors while it is under review, and for all readers after the merge', async () => {
    const id = await book(), pdf = await sends(boss, 'Board minutes.pdf', filing(2))
    const draft = idIn(await boss.edit(id, cites(pdf), { draft: 'new' }), 'draft')
    expect([await isOpen(boss, pdf), await isOpen(ben, pdf)]).toEqual([true, false])
    await again(boss, id, draft, cell('B2', 61))
    await ben.edit(id, cell('B2', 62))
    await boss.do('merge', { id, draft, baseRevision: numberIn(await boss.read(id)) })
    expect(await isOpen(ben, pdf)).toBe(true)
    await again(boss, id, draft, cell('D9', 1))
    expect(await isOpen(ben, pdf)).toBe(false)
  }, 300_000)
  it('P03 gives nothing at the address of a draft that is private again', async () => {
    const id = await book(), draft = await inReview(id), url = idIn(await ben.do('download', { id, draft, format: 'office' }), 'url')
    await again(boss, id, draft, cell('D9', 1))
    expect((await fetch(url)).status).toBe(404)
  }, 300_000)
  it('P03 does nothing that an app asked for after the person has ended its session', async () => {
    const id = await book(), agent = await agentOf(boss), waits = approvalOf(await agent.send('delete', { id, changeId: agent.changeId() }))
    const its = good(await real.office.settings.sessions(boss.key)).find((s) => s.kind === 'agent')
    good(await real.office.settings.endSession(boss.key, its?.id ?? ''))
    expect(await boss.send('decide', { id: waits, decisions: [{ item: waits, choice: 'approve' }], changeId: boss.changeId() })).toMatchObject({ refused: 'invalid' })
    expect(good(await real.office.settings.approval(boss.key, waits)).state).toBe('withdrawn')
    expect(await boss.read(id)).toMatchObject({ revision: 1 })
  }, 300_000)
  it('P03 lets nobody in with an invitation of somebody who is no administrator any more', async () => {
    const { office } = real, its = await idOf(ben)
    good(await office.settings.setAdministrator(boss.key, its, true))
    const { key } = good(await office.settings.invite(ben.key, 'guest@harbour.test', true))
    expect(await office.signIn.invitation(key)).toMatchObject({ email: 'guest@harbour.test' })
    good(await office.settings.setAdministrator(boss.key, its, false))
    const { arrival } = await office.signIn.arrive({ issuer: 'https://test', subject: 'guest', email: 'guest@harbour.test', emailChecked: true, name: 'Guest' })
    expect(await office.signIn.invitation(key)).toBeUndefined()
    expect(isRefusal(await office.signIn.acceptInvite(arrival, key))).toBe(true)
  }, 300_000)
  it('L09 opens a filing that only a hidden sheet or slide cites for its editors, and for viewers again once it is shown', async () => {
    const viewer = await joins(real.office, acme, 'vera'), its = await idOf(viewer)
    const added = async (type: string, edits: readonly Readonly<Record<string, unknown>>[]): Promise<string> => {
      const id = idIn(await boss.do('create', { type, title: `With a hidden ${type}` }))
      await boss.edit(id, edits)
      for (const [to, role] of [[its, 'viewer'], [await idOf(ben), 'editor']] as const) await sharesWith(boss, id, to, role)
      return id
    }
    const layout = 'Title Only', where = 'end', book = await added('spreadsheet', [{ edit: 'addSheet', name: 'Deal' }]), deck = await added('deck', [{ edit: 'addSlide', layout, where, title: 'One' }, { edit: 'addSlide', layout, where, title: 'Two' }])
    const places = [
      { id: book, at: 'Deal!C2', elsewhere: 'Sheet1!C2', hides: (hidden: boolean) => ({ edit: 'setSheetView', sheet: 'Deal', hidden }) },
      { id: deck, at: 'Slide 2/Title 1', elsewhere: 'Slide 1/Title 1', hides: (hidden: boolean) => ({ edit: 'setSlide', slide: 'Slide 2', hidden }) },
    ]
    for (const { id, at, elsewhere, hides } of places) {
      const pdf = await sends(boss, 'Target.pdf', filing(2)), cite = (place: string) => ({ edit: 'citeSource', at: place, upload: pdf, quote: '60', page: 1 }), seen = async (): Promise<readonly boolean[]> => [await isOpen(viewer, pdf), await isOpen(ben, pdf)]
      await boss.edit(id, [cite(at)])
      expect([at, await seen()]).toEqual([at, [true, true]])
      await boss.edit(id, [hides(true)])
      expect([at, await seen()]).toEqual([at, [false, true]])
      const own = idIn(await viewer.do('create', { type: 'spreadsheet', title: 'Own' })), look = await viewer.read(own)
      expect(await viewer.send('edit', { id: own, baseRevision: numberIn(look), request: idIn(look, 'request'), seen: [idIn(look, 'seen')], edits: cites(pdf, 'Sheet1!A1'), changeId: viewer.changeId() })).toMatchObject({ refused: 'not_allowed' })
      await boss.edit(id, [cite(elsewhere)])
      expect([at, await seen()]).toEqual([at, [true, true]])
      await boss.do('undo', { of: [idIn(await boss.edit(id, [hides(false)]), 'change')] })
      expect([at, await seen()]).toEqual([at, [true, true]])
    }
  }, 600_000)
  it('P03 keeps no file that it sends in a cache on the way', async () => {
    const id = await book(), pdf = await sends(boss, 'Filing.pdf', filing(2)), download = idIn(await boss.do('download', { id, format: 'office' }), 'url'), headers = { authorization: `Bearer ${boss.key}` }
    await boss.edit(id, cites(pdf))
    for (const url of [download, `${real.origin}/v1/sources/${pdf}`, `${real.origin}/v1/files/${id}/snapshot`]) {
      const answer = await fetch(url, { headers })
      expect([url, answer.status, answer.headers.get('cache-control')?.includes('no-store')]).toEqual([url, 200, true])
    }
  }, 300_000)
  it('V03 does not run an edit that waited for a yes while the licence ended', async () => {
    const other = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Plan' })), id = await book()
    await boss.edit(other, cell('A1', 100))
    const asked = await boss.edit(id, [{ edit: 'linkTo', at: 'Sheet1!E1', artifact: other, address: 'Sheet1!A1' }])
    expect(asked).toMatchObject({ status: 'waiting_for_approval' })
    for (let hour = 0; hour < 24 * 7; hour++) { real.clock.passes(3_600_000); await real.office.licence?.keepTime() }
    expect(await boss.approve(asked)).toMatchObject({ refused: 'not_allowed', message: saying('ended') })
    expect(numberIn(await boss.read(id))).toBe(1)
    await takesFrom(boss, id, await idOf(ben))
  }, 600_000)
})
