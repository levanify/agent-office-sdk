import { mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { archiveFile, finishMove, forgetMovedIn, keysFile, moveIn, moveOut, newMoveKey, openMovedIn, People, peopleFile, stayHere, staysBehind, travels, type MovedIn, type Office, type OutsidePlace } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { fillEveryKind } from '../access/both-filled.ts'
import { Browser } from './browser.ts'
import { pausedAfter, waitsOrEnds } from './pausing.ts'
import { foundAnywhere, rowsOf } from './searched-everywhere.ts'
import { agentOf, Caller, comesBack, company, good, holding, idIn, joins, makePlace, openOffice, saying, type Company, type Place } from './test-office.ts'

const own = newMoveKey(), comesLater = { refused: 'again' }, shut = { refused: 'closed' }
interface Filled { readonly its: Company; readonly ben: Caller; readonly cleo: Caller; readonly plan: string; readonly secret: string }

describe('moving an organisation', () => {
  let here: Place, there: Place, office: Office, next: Office, outside: string
  const gone = (which: string): OutsidePlace => ({ list: join(outside, `${which}.txt`), number: join(outside, `${which}-last`) })
  const opens = (): void => { office = openOffice(here, { outside: gone('here') }); next = openOffice(there, { outside: gone('there') }) }
  const folder = (): Promise<string> => mkdtemp(join(outside, 'move-'))
  const asks = async ({ its }: Filled, code = own.code): Promise<void> => { good(await office.settings.askToMove(its.boss.key, code, new Date())); await here.database.ask('update move_out set goes_from = now() where organisation_id = $1', [its.id]) }
  const goesOut = ({ its }: Filled, to: string) => moveOut({ owner: here.database.owner, files: here.folder, organisation: its.id, to })
  const comesIn = (from: string, key = own.privateKey): Promise<MovedIn> => moveIn({ owner: there.database.owner, files: there.folder, from, privateKey: key })
  const listIn = async (from: string): Promise<People> => People.parse(JSON.parse(await readFile(join(from, peopleFile), 'utf8')))
  const approves = async (from: string, { its, ben, cleo }: Filled, gets: Readonly<Record<string, string | null>> = {}): Promise<void> => {
    const list = await listIn(from), emails: Readonly<Record<string, string | null>> = { [its.boss.key]: 'boss@own.test', [ben.key]: 'ben@own.test', [cleo.key]: null, ...gets }, people = new Map<string, string | null>()
    for (const who of [its.boss, ben, cleo]) people.set(await personOf(who), emails[who.key] ?? null)
    await writeFile(join(from, peopleFile), JSON.stringify({ ...list, approvedBy: 'Boss', people: list.people.map((p) => ({ ...p, signsInAs: people.get(p.person) ?? null })) }))
  }
  const persons = new Map<string, string>()
  const personOf = async (who: Caller): Promise<string> => {
    const known = persons.get(who.key)
    if (known !== undefined) return known
    const { person } = good(await office.settings.me(who.key))
    persons.set(who.key, person.id)
    return person.id
  }
  const reads = async (from: string): Promise<Extract<MovedIn, { readonly waitsFor: 'opening' }>> => { const done = await comesIn(from); if (done.waitsFor !== 'opening') throw new Error('The list is not filled in'); return done }
  const finishes = ({ its }: Filled, receipt: string): Promise<string> => finishMove({ owner: here.database.owner, outside: gone('here'), organisation: its.id, receipt })
  const starts = (from: string, { its }: Filled, opening: string) => openMovedIn({ owner: there.database.owner, from, organisation: its.id, opening, outside: gone('there') })
  const arrives = (email: string, at = next) => at.signIn.arrive({ issuer: 'https://own', subject: email, email, emailChecked: true, name: 'New name' })
  const signsIn = async (email: string, key: string): Promise<Caller> => {
    const { arrival } = await arrives(email), id = await next.signIn.acceptInvite(arrival, key)
    if (typeof id !== 'string') throw new Error(id.message)
    return new Caller(next, good(await next.signIn.start(arrival, good(await next.signIn.choose(arrival, id)).print)).key)
  }
  const filled = async (name: string): Promise<Filled> => {
    const its = await company(office, name), ben = await joins(office, its, 'ben', 'editor'), cleo = await joins(office, its, 'cleo', 'editor')
    await fillEveryKind(its, ben)
    const plan = await its.boss.note('Plan', ['The plan', 5], its.shared), secret = await ben.note('Zirkonium', ['The Quetzalweg is closed'], its.shared), alone = await cleo.note('Xylophia', ['only Cleo'], its.shared)
    for (const [who, id] of [[ben, secret], [cleo, alone]] as const) good(await who.approve(await who.send('share', { id, change: { kind: 'restrict', on: true }, changeId: who.changeId() })))
    await its.boss.edit(plan, [{ edit: 'setLine', at: 'L1', to: { text: 'The second plan' } }])
    await office.care.run()
    for (const who of [its.boss, ben, cleo]) await personOf(who)
    return { its, ben, cleo, plan, secret }
  }
  const everythingMoves = async (all: Filled): Promise<{ readonly from: string; readonly links: Awaited<ReturnType<typeof starts>> }> => {
    const from = await folder()
    await asks(all)
    await goesOut(all, from)
    expect(await comesIn(from)).toMatchObject({ waitsFor: 'people' })
    await approves(from, all)
    return { from, links: await starts(from, all, await finishes(all, (await reads(from)).receipt)) }
  }
  beforeAll(async () => { here = await makePlace(); there = await makePlace(); outside = await mkdtemp(join(tmpdir(), 'office-move-')); opens() }, 180_000)
  afterAll(async () => { await office.close(); await next.close(); await here.drop(); await there.drop(); await rm(outside, { recursive: true, force: true }) }, 180_000)

  it('V08 says what happens, lets only an administrator ask, and gives the owners of locked files a week', async () => {
    const all = await filled('asking'), { its, ben } = all, { port } = await office.listen({ port: 0 })
    expect((await new Browser(`http://127.0.0.1:${port}`).get('/organisation/move')).status).toBe(303)
    expect(await office.settings.askToMove(ben.key, own.code, new Date())).toMatchObject({ refused: 'not_allowed' })
    expect(await office.settings.askToMove((await agentOf(its.boss)).key, own.code, new Date())).toMatchObject({ refused: 'not_allowed' })
    expect(await office.settings.askToMove(its.boss.key, 'office-move-abc', new Date())).toMatchObject({ refused: 'invalid' })
    const at = new Date('2027-01-10T10:00:00Z')
    expect(await office.settings.askToMove(its.boss.key, own.code, at)).toEqual({ from: new Date('2027-01-17T10:00:00Z') })
    expect((await new Browser(`http://127.0.0.1:${port}`).send('GET', '/v1/me', undefined, { authorization: `Bearer ${ben.key}` })).json).toMatchObject({ notice: saying('boss has asked to move asking to another server, from 17 January 2027 on') })
    expect((await new Browser(`http://127.0.0.1:${port}`).send('GET', '/v1/me', undefined, { authorization: `Bearer ${ben.key}` })).json).toMatchObject({ notice: saying('whoever runs the new server can reach everything') })
    await expect(goesOut(all, await folder())).rejects.toMatchObject({ reason: 'not_yet' })
    expect(await ben.lines(all.plan)).toEqual(['The second plan', '5'])
    expect(await office.settings.cancelMove(its.boss.key)).toBe(true)
    await expect(goesOut(all, await folder())).rejects.toMatchObject({ reason: 'not_asked' })
  }, 180_000)

  it('V08 brings every file with its history, folders, people and sharing, and lets nobody in before the list is approved', async () => {
    const all = await filled('acme'), { its, ben, cleo, plan, secret } = all, agent = await agentOf(its.boss), from = await folder()
    const link = good(await its.boss.send('download', { id: plan, format: 'office' })), history = await its.boss.do('fetch', { id: plan, what: 'history' }), before = await rowsOf(here, its.id), old = await its.boss.lines(plan, { revision: 2 })
    await asks(all)
    expect(await goesOut(all, from)).toMatchObject({ name: 'acme', restricted: 2, leftOut: 0 })
    for (const who of [its.boss, ben, agent]) expect(await who.send('fetch', { id: plan, what: 'content' })).toMatchObject(comesLater)
    expect(await comesIn(from)).toEqual({ waitsFor: 'people', list: join(from, peopleFile) })
    expect(await rowsOf(there, its.id)).toEqual({})
    await expect(reads(from)).rejects.toMatchObject({ reason: 'not_approved' })
    await approves(from, all, { [its.boss.key]: null })
    await expect(reads(from)).rejects.toMatchObject({ reason: 'no_administrator' })
    await approves(from, all)
    const done = await reads(from)
    expect(done).toMatchObject({ organisation: its.id, restricted: 2, stay: ['cleo'] })
    expect((await arrives('ben@own.test')).organisations).toEqual([])
    await expect(starts(from, all, 'opening_guess')).rejects.toMatchObject({ reason: 'wrong_code' })
    await expect(finishes(all, 'receipt_guess')).rejects.toMatchObject({ reason: 'wrong_receipt' })
    const opening = await finishes(all, done.receipt)
    for (const who of [its.boss, ben, agent]) expect(await who.send('fetch', { id: plan, what: 'content' })).toMatchObject({ refused: 'no_session' })
    const { arrival: comes } = await office.signIn.arrive({ issuer: 'https://test', subject: 'boss@acme', email: 'boss@acme.test', emailChecked: true, name: 'boss' })
    expect(await office.signIn.closed(comes)).toMatchObject([{ id: its.id, closed_for: 'moved', closed_by: 'boss' }])
    expect((await fetch(new URL(new URL(idIn(link, 'url')).pathname + new URL(idIn(link, 'url')).search, `http://127.0.0.1:${(await office.listen({ port: 0 })).port}`))).status).toBe(404)
    expect(await comesBack(office, its, 'boss', 'acme')).toBeUndefined()
    await expect(stayHere(here.database.owner, its.id)).rejects.toMatchObject({ reason: 'has_moved' })

    const links = await starts(from, all, opening), keyOf = (email: string): string => links.find((l) => l.email === email)?.key ?? ''
    expect(links.map((l) => l.email).sort()).toEqual(['ben@own.test', 'boss@own.test'])
    expect(await next.signIn.acceptInvite((await arrives('eve@own.test')).arrival, keyOf('ben@own.test'))).toMatchObject({ message: saying('for another email address') })
    const boss = await signsIn('boss@own.test', keyOf('boss@own.test')), newBen = await signsIn('ben@own.test', keyOf('ben@own.test'))
    expect(good(await next.settings.me(newBen.key))).toMatchObject({ person: { id: await personOf(ben), name: 'ben', email: 'ben@own.test' }, administrator: false })
    expect(await boss.lines(plan)).toEqual(['The second plan', '5'])
    expect((await boss.do('fetch', { id: plan, what: 'history' }))['changes']).toEqual(history['changes'])
    expect(await boss.lines(plan, { revision: 2 })).toEqual(old)
    await newBen.edit(plan, [{ edit: 'setLine', at: 'L1', to: { text: 'On our own server' } }])
    expect((await newBen.do('search', { query: 'own server' }))['results']).toEqual(holding({ id: plan }))
    expect(await newBen.lines(secret)).toEqual(['The Quetzalweg is closed'])
    expect(await boss.send('fetch', { id: secret, what: 'content' })).toMatchObject({ refused: 'not_found' })
    expect(good(await next.settings.ownerless(boss.key)).map((f) => f.id)).toHaveLength(1)
    expect((await arrives('cleo@own.test')).organisations).toEqual([])
    expect(await personOf(cleo)).toBeDefined()
    const after = await rowsOf(there, its.id)
    for (const table of ['artifact', 'folder', 'folder_change', 'snapshot', 'draft', 'draft_file', 'review_item', 'workspace', 'team']) expect([table, after[table]]).toEqual([table, before[table]])
    for (const table of ['job', 'approval', 'upload', 'export', 'signing_key']) expect([table, (await there.database.ask(`select count(*)::int as n from "${table}" where organisation_id = $1 and to_jsonb("${table}")::text like '%' || $2 || '%'`, [its.id, 'ar_']))[0]]).toEqual([table, { n: 0 }])
  }, 180_000)

  it('V08 locks each restricted file for itself, and the archive opens only with the key of the new server', async () => {
    const all = await filled('locked'), from = await folder()
    await asks(all)
    await goesOut(all, from)
    const words = ['Zirkonium', 'Quetzalweg', 'The second plan', 'locked'], bytes = (await readFile(join(from, archiveFile))).toString('latin1') + (await readFile(join(from, keysFile))).toString('latin1')
    expect(words.filter((word) => bytes.includes(word))).toEqual([])
    await expect(comesIn(from, newMoveKey().privateKey)).rejects.toMatchObject({ reason: 'other_server' })
    const whole = await readFile(join(from, archiveFile)), changed = Buffer.from(whole)
    changed.writeUInt8(changed.readUInt8(changed.length - 1) ^ 1, changed.length - 1)
    for (const [broken, reason] of [[changed, 'damaged'], [whole.subarray(0, whole.length - 40), 'cut_off'], [Buffer.concat([whole, whole.subarray(0, 60)]), 'damaged']] as const) {
      await writeFile(join(from, archiveFile), broken)
      await expect(comesIn(from)).rejects.toMatchObject({ reason })
    }
    await writeFile(join(from, archiveFile), whole)
    await comesIn(from)
    expect(JSON.stringify(await listIn(from))).not.toContain('Zirkonium')
    expect(await rowsOf(there, all.its.id)).toEqual({})
    await stayHere(here.database.owner, all.its.id)
    expect(await all.ben.lines(all.secret)).toEqual(['The Quetzalweg is closed'])
  }, 180_000)

  it('V08 waits for an edit that is being saved, and takes it along', async () => {
    const all = await filled('editing'), { its, ben, plan } = all, from = await folder()
    await asks(all)
    const pause = await pausedAfter(here, 'insert', 'sent', `new.organisation_id = '${its.id}'`), edit = ben.tryEdit(plan, [{ edit: 'setLine', at: 'L1', to: { text: 'Just in time' } }])
    await pause.reached()
    const copying = goesOut(all, from)
    await waitsOrEnds(here, copying)
    await pause.goOn()
    good(await edit)
    await copying
    await pause.drop()
    expect(await ben.tryEdit(plan, [{ edit: 'setLine', at: 'L1', to: { text: 'Too late' } }])).toMatchObject(comesLater)
    await comesIn(from)
    await approves(from, all, { [its.boss.key]: 'edith@own.test', [ben.key]: 'busy@own.test' })
    expect(await next.signIn.foundOrganisation((await arrives('busy@own.test')).arrival, 'busy')).toEqual(saying('o_'))
    const links = await starts(from, all, await finishes(all, (await reads(from)).receipt)), keyOf = (email: string): string => links.find((l) => l.email === email)?.key ?? ''
    expect(await next.signIn.acceptInvite((await arrives('busy@own.test')).arrival, keyOf('busy@own.test'))).toMatchObject({ message: saying('You belong to another organisation') })
    expect((await (await signsIn('edith@own.test', keyOf('edith@own.test'))).lines(plan))[0]).toBe('Just in time')
  }, 180_000)

  it('V08 leaves a restricted file behind that its owner has put into the bin', async () => {
    const all = await filled('binning'), { its, ben, secret } = all, from = await folder()
    good(await ben.approve(await ben.send('delete', { id: secret, changeId: ben.changeId() })))
    await asks(all)
    expect(await goesOut(all, from)).toMatchObject({ restricted: 1, leftOut: 1 })
    await comesIn(from)
    await approves(from, all)
    await reads(from)
    expect(await foundAnywhere(there, [secret])).toEqual([])
    await forgetMovedIn({ owner: there.database.owner, files: there.folder, organisation: its.id })
    expect((await foundAnywhere(there, [its.id]))).toEqual([])
    await stayHere(here.database.owner, its.id)
  }, 180_000)

  it.each(['change', 'grant', 'organisation'])('V08 changes nothing on either side when the new server stops while it writes %s, and goes on when it is asked again', async (table) => {
    const all = await filled(`stops${table}`), { its, ben, plan } = all, from = await folder(), timing = table === 'organisation' ? 'before update' : 'before insert'
    await asks(all)
    await goesOut(all, from)
    await comesIn(from)
    await approves(from, all)
    await there.database.ask(`create function stops() returns trigger language plpgsql as $$ begin raise exception 'the server stopped'; end $$`)
    await there.database.ask(`create trigger stops ${timing} on "${table}" for each row execute function stops()`)
    await expect(reads(from)).rejects.toMatchObject({ message: saying('the server stopped') })
    expect(await foundAnywhere(there, [its.id])).toEqual([])
    await there.database.ask(`drop trigger stops on "${table}"`)
    await there.database.ask('drop function stops()')
    const { receipt } = await reads(from)
    expect((await reads(from)).receipt).toBe(receipt)
    await stayHere(here.database.owner, its.id)
    expect(await ben.lines(plan)).toEqual(['The second plan', '5'])
    await expect(finishes(all, receipt)).rejects.toMatchObject({ reason: 'no_archive' })
    await forgetMovedIn({ owner: there.database.owner, files: there.folder, organisation: its.id })
    expect(await foundAnywhere(there, [its.id])).toEqual([])
  }, 180_000)

  it('V08 opens the old side again when the archive cannot be written, and can start anew after it', async () => {
    const all = await filled('nodisk'), { its, ben, plan } = all, from = await folder()
    await asks(all)
    const [path] = (await here.database.ask('select path from snapshot where organisation_id = $1 limit 1', [its.id])).map((r) => String(r['path'])), file = join(here.folder, path ?? ''), bytes = await readFile(file)
    await rm(file)
    await expect(goesOut(all, from)).rejects.toMatchObject({ code: 'ENOENT' })
    expect(await readdir(from)).not.toContain(keysFile)
    expect(await ben.lines(plan)).toEqual(['The second plan', '5'])
    await writeFile(file, bytes)
    expect(await goesOut(all, from)).toMatchObject({ name: 'nodisk' })
    await stayHere(here.database.owner, its.id)
  }, 180_000)

  it('V08 is never open on both sides, wherever the old server stops, also after its database went back', async () => {
    const all = await filled('never'), { its, ben, plan } = all, from = await folder()
    await asks(all)
    await goesOut(all, from)
    await comesIn(from)
    await approves(from, all)
    const { receipt } = await reads(from)
    await next.close()
    next = openOffice(there, { outside: gone('there') })
    await next.listen({ port: 0 })
    await next.plans.look(its.id)
    await next.plans.run()
    expect((await rowsOf(there, its.id))['artifact']).toBeGreaterThan(3)
    await here.database.ask(`create function stops() returns trigger language plpgsql as $$ begin raise exception 'the server stopped'; end $$`)
    await here.database.ask(`create constraint trigger stops after update on organisation deferrable initially deferred for each row when (new.closed_for = 'moved') execute function stops()`)
    await expect(finishes(all, receipt)).rejects.toMatchObject({ message: saying('the server stopped') })
    expect(await ben.send('fetch', { id: plan, what: 'content' })).toMatchObject(comesLater)
    expect(await next.signIn.arrive({ issuer: 'https://own', subject: 'new', email: 'new@own.test', emailChecked: true, name: 'n' })).toMatchObject({ organisations: [] })
    await here.database.ask('drop trigger stops on organisation')
    await here.database.ask('drop function stops()')
    await here.database.ask('update organisation set closed_at = null, closed_for = null where id = $1', [its.id])
    await office.close()
    office = openOffice(here, { outside: gone('here') })
    await office.listen({ port: 0 })
    expect(await ben.on(office).send('fetch', { id: plan, what: 'content' })).toMatchObject(shut)
    const opening = await finishes(all, receipt)
    expect(await finishes(all, receipt)).toBe(opening)
    expect((await starts(from, all, opening)).length).toBe(2)
    await here.database.ask("update organisation set closed_at = closed_at - interval '30 days' where id = $1", [its.id])
    await office.plans.look(its.id)
    await office.plans.run()
    expect(await foundAnywhere(here, [its.id])).toEqual([])
  }, 180_000)

  it('V08 comes back the same way, when the old copy is gone', async () => {
    const all = await filled('returns'), { its, plan } = all, { links } = await everythingMoves(all)
    await expect((async () => { const from = await folder(); await there.database.ask("insert into move_out (organisation_id, code, asked_by, goes_from) select $1, $2, person_id, now() from member where organisation_id = $1 limit 1", [its.id, own.code]); await moveOut({ owner: there.database.owner, files: there.folder, organisation: its.id, to: from }); await moveIn({ owner: here.database.owner, files: here.folder, from, privateKey: own.privateKey }); await approves(from, all); return moveIn({ owner: here.database.owner, files: here.folder, from, privateKey: own.privateKey }) })()).rejects.toMatchObject({ reason: 'here_already' })
    expect(links).toHaveLength(2)
    await here.database.ask("update organisation set closed_at = closed_at - interval '30 days' where id = $1", [its.id])
    await office.plans.look(its.id)
    await office.plans.run()
    const from = await folder()
    await moveOut({ owner: there.database.owner, files: there.folder, organisation: its.id, to: from })
    const back = () => moveIn({ owner: here.database.owner, files: here.folder, from, privateKey: own.privateKey })
    await back()
    await approves(from, all)
    const done = await back()
    if (done.waitsFor !== 'opening') throw new Error('The list is not filled in')
    await office.close()
    office = openOffice(here, { outside: gone('here') })
    await office.listen({ port: 0 })
    const opening = await finishMove({ owner: there.database.owner, outside: gone('there'), organisation: its.id, receipt: done.receipt })
    const [first] = (await openMovedIn({ owner: here.database.owner, from, organisation: its.id, opening, outside: gone('here') })).filter((l) => l.email === 'boss@own.test')
    const { arrival } = await arrives('boss@own.test', office), id = await office.signIn.acceptInvite(arrival, first?.key ?? '')
    expect(id).toBe(its.id)
    const boss = new Caller(office, good(await office.signIn.start(arrival, good(await office.signIn.choose(arrival, its.id)).print)).key)
    expect(await boss.lines(plan)).toEqual(['The second plan', '5'])
    await office.close()
    office = openOffice(here, { outside: gone('here') })
    await office.listen({ port: 0 })
    expect(await boss.on(office).lines(plan)).toEqual(['The second plan', '5'])
  }, 180_000)

  it('V08 decides about every table of an organisation whether it comes along', async () => {
    const tables = (await here.database.ask("select c.table_name as name from information_schema.columns c where c.table_schema = 'public' and c.column_name = 'organisation_id' order by 1")).map((r) => String(r['name']))
    expect([...travels, ...staysBehind].sort()).toEqual([...tables].sort())
  })
})
