import { execFile } from 'node:child_process'
import { mkdtemp, readFile, rename, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { archiveFile, keysFile, People, peopleFile, type Office } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { Browser } from './browser.ts'
import { company, good, joins, makePlace, matching, openOffice, saying, type Company, type Place } from './test-office.ts'

const program = fileURLToPath(new URL('../../../../app/src/server/move.ts', import.meta.url)), guide = fileURLToPath(new URL('../../../../docs/guide/run-it.md', import.meta.url))
interface Said { readonly code: unknown; readonly says: string; readonly wrong: string }
const words = ({ code, says, wrong }: Said): string => { expect([code, wrong]).toEqual([0, '']); return says.trim() }
const lastWord = (said: Said): string => words(said).split(/\s/).at(-1) ?? ''

describe('moving an organisation with nothing but the program and the guide', () => {
  let here: Place, there: Place, office: Office, next: Office, folders: string, its: Company, web: Browser
  const runs = (place: Place, ...what: readonly string[]): Promise<Said> => new Promise((go) => {
    const owner = new URL(place.database.owner)
    owner.password = ''
    execFile(process.execPath, [program, ...what], { env: { PATH: process.env['PATH'], OFFICE_DATABASE: owner.toString(), OFFICE_DATABASE_PASSWORD: place.database.password, OFFICE_FILES: place.folder, OFFICE_ADDRESS: 'http://localhost:1' } }, (error, says, wrong) => { go({ code: error === null ? 0 : error.code, says, wrong }) })
  })
  const old = (...what: readonly string[]): Promise<Said> => runs(here, ...what), fresh = (...what: readonly string[]): Promise<Said> => runs(there, ...what)
  beforeAll(async () => {
    here = await makePlace(); there = await makePlace(); folders = await mkdtemp(join(tmpdir(), 'office-move-'))
    office = openOffice(here); next = openOffice(there)
    its = await company(office, 'acme')
    await joins(office, its, 'ben', 'editor')
    await its.boss.note('Plan', ['one', 2], its.shared)
    const { port } = await office.listen({ port: 0 })
    web = new Browser(`http://127.0.0.1:${port}`)
    await next.signIn.firstKey()
  }, 900_000)
  afterAll(async () => { await office.close(); await next.close(); await here.drop(); await there.drop(); await rm(folders, { recursive: true, force: true }) }, 900_000)

  it('V08 shows every step when it is called with nothing, and the guide has each of them', async () => {
    const { code, says, wrong } = await fresh(), text = await readFile(guide, 'utf8'), steps = [...wrong.matchAll(/^ {2}([a-z]+) /gm)].map((m) => m[1] ?? '')
    expect([code, says, steps]).toEqual([1, '', ['code', 'in', 'open', 'forget', 'out', 'finish', 'stay']])
    expect(steps.filter((step) => !new RegExp(`(^ *|\`)move ${step}\\b`, 'm').test(text))).toEqual([])
  }, 60_000)
  it('V08 goes from the code of the new server to a link for each person, with a sentence for each step too early', async () => {
    const out = await mkdtemp(join(folders, 'out-')), into = await mkdtemp(join(folders, 'in-')), code = words(await fresh('code')), boss = { authorization: `Bearer ${its.boss.key}` }
    expect(await old('out', its.id, out)).toMatchObject({ code: 1, says: '', wrong: saying('/organisation/move') })
    good(await office.settings.askToMove(its.boss.key, code, new Date()))
    const page = await web.get('/organisation/move', boss)
    expect(page.status === 303 || page.text.includes(its.id)).toBe(true)
    expect(words(await old('out', its.id, out))).toContain(archiveFile)
    expect((await web.get('/v1/me', boss)).json).toMatchObject({ error: { refused: 'again' } })
    expect(await fresh('in', into)).toMatchObject({ code: 1, wrong: saying(keysFile) })
    for (const file of [archiveFile, keysFile]) await rename(join(out, file), join(into, file))
    expect(words(await fresh('in', into))).toContain(peopleFile)
    expect(await fresh('in', into)).toMatchObject({ code: 1, wrong: saying('approvedBy') })
    const written = await readFile(join(into, peopleFile), 'utf8'), list = People.parse(JSON.parse(written))
    await writeFile(join(into, peopleFile), written.replace('"signsInAs": null', '"signsInAs": ben@own.test'))
    expect(await fresh('in', into)).toMatchObject({ code: 1, wrong: matching(/people\.json cannot be read.*quotation mark/) })
    expect(list.people.map((p) => [p.name, p.administrator, p.signsInAs])).toEqual([['ben', false, null], ['boss', true, null]])
    await writeFile(join(into, peopleFile), JSON.stringify({ ...list, approvedBy: 'Boss', people: list.people.map((p) => ({ ...p, signsInAs: `${p.name}@own.test` })) }))
    const receipt = lastWord(await fresh('in', into))
    expect(lastWord(await fresh('in', into))).toBe(receipt)
    expect(await old('finish', its.id, `${receipt}x`)).toMatchObject({ code: 1, wrong: saying('receipt') })
    const opening = lastWord(await old('finish', its.id, receipt))
    expect(lastWord(await old('finish', its.id, receipt))).toBe(opening)
    const links = words(await fresh('open', into, its.id, opening))
    expect([...links.matchAll(/^(\w+) {2}(\S+) {2}http:\/\/localhost:1\/#invite=\S+$/gm)].map((m) => [m[1], m[2]])).toEqual([['ben', 'ben@own.test'], ['boss', 'boss@own.test']])
    const key = new URLSearchParams(/#(\S+)/.exec(links.split('\n').find((line) => line.startsWith('boss')) ?? '')?.[1]).get('invite') ?? '', { arrival } = await next.signIn.arrive({ issuer: 'https://own', subject: 'boss', email: 'boss@own.test', emailChecked: true, name: 'Boss' })
    expect(await next.signIn.acceptInvite(arrival, key)).toBe(its.id)
    expect(await old('stay', its.id)).toMatchObject({ code: 1, says: '' })
    expect(await fresh('forget', its.id)).toMatchObject({ code: 1, says: '' })
  }, 900_000)
  it('V08 opens the old side again with "stay", and "forget" removes what the new one has read', async () => {
    const other = await company(office, 'calls'), folder = await mkdtemp(join(folders, 'both-'))
    good(await office.settings.askToMove(other.boss.key, words(await fresh('code')), new Date()))
    words(await old('out', other.id, folder)); words(await fresh('in', folder))
    const list = z.record(z.string(), z.unknown()).parse(JSON.parse(await readFile(join(folder, peopleFile), 'utf8'))), { people } = People.parse(list)
    await writeFile(join(folder, peopleFile), JSON.stringify({ ...list, approvedBy: 'Boss', people: people.map((p) => ({ ...p, signsInAs: p.emailBefore })) }))
    words(await fresh('in', folder))
    words(await old('stay', other.id)); words(await fresh('forget', other.id))
    words(await old('out', other.id, await mkdtemp(join(folders, 'again-')))); words(await old('stay', other.id))
    expect(await there.database.ask('select 1 as there from organisation where id = $1', [other.id])).toEqual([])
    expect(await other.boss.send('search', { what: 'files' })).not.toHaveProperty('refused', 'closed')
  }, 900_000)
})
