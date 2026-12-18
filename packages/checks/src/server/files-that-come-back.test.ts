import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { company, good, idIn, joins, saying } from './test-office.ts'
import { cellsIn, clashesIn, eitherSide, given, inOffice, merges, openFiles, sendBack, sent, settles, sheetWith, type Files } from './changed-in-office.ts'

const plan = [['Region', 'FY26'], ['EMEA', 100], ['AMER', 250], ['APAC', 70], ['Total', '=SUM(B2:B4)']]
const typed = (from: number, to: number) => (text: string, path: string): string => (path.includes('worksheets/') ? text.replace(`<v>${from}</v>`, `<v>${to}</v>`) : text)
describe('a file that comes back from Office', () => {
  let files: Files
  beforeAll(async () => { files = await openFiles() }, 90_000)
  afterAll(async () => { await files.close() }, 60_000)

  it('F11 F08 opens what was changed in Excel as a draft, and merges it with what others did meanwhile', async () => {
    const { boss, mia, acme } = files, id = await sheetWith(boss, 'Plan', plan, acme.shared), bytes = await given(boss, id)
    await mia.edit(id, [{ edit: 'insertRows', before: 'Sheet1!3', values: [['LATAM', 5]] }, { edit: 'setCells', at: 'Sheet1!B4', values: [[71]] }])
    const back = good(await sendBack(boss, 'xlsx', inOffice(bytes, typed(100, 130)))), draft = idIn(back, 'draft')
    expect(back).toMatchObject({ status: 'done', id, type: 'spreadsheet', existed: true, reviewUrl: saying(id) })
    expect(await cellsIn(mia, id, 'Sheet1!B2:B6')).toEqual([[100], [5], [250], [71], [426]])
    expect(await cellsIn(boss, id, 'Sheet1!B2:B5', { draft })).toEqual([[130], [250], [70], [450]])
    expect(await mia.send('fetch', { id, what: 'content', draft })).toMatchObject({ refused: 'not_found' })
    expect(await settles(boss, id, draft, eitherSide('draft'))).toMatchObject({ status: 'merged' })
    expect(await cellsIn(mia, id, 'Sheet1!B2:B6')).toEqual([[130], [5], [250], [71], [456]])
  })
  it('F11 E11 asks a person where both changed the same number, and loses neither', async () => {
    const { boss, mia, acme } = files, id = await sheetWith(boss, 'Both', plan, acme.shared), bytes = await given(boss, id)
    await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[111]] }])
    const draft = idIn(good(await sendBack(boss, 'xlsx', inOffice(bytes, (text, path) => typed(250, 260)(typed(100, 130)(text, path), path)))), 'draft')
    expect(await merges(boss, id, draft)).toMatchObject({ status: 'needs_review' })
    expect((await clashesIn(mia, id, draft)).find((c) => c.choices.length === 2)).toMatchObject({ place: 'Sheet1!B2', main: { value: 111 }, draft: { value: 130 } })
    expect(await cellsIn(boss, id, 'Sheet1!B2:B5')).toEqual([[111], [250], [70], [431]])
    expect(await settles(mia, id, draft, eitherSide('main'))).toMatchObject({ status: 'merged' })
    expect(await cellsIn(boss, id, 'Sheet1!B2:B5')).toEqual([[111], [260], [70], [441]])
  })
  it('F11 says that nothing changed, and takes the same file twice only once', async () => {
    const { boss, acme } = files, id = await sheetWith(boss, 'Twice', plan, acme.shared), bytes = await given(boss, id), changed = inOffice(bytes, typed(70, 75))
    const same = good(await sendBack(boss, 'xlsx', bytes))
    expect([same['id'], same['draft'], same['notes']]).toEqual([id, undefined, [saying('Nothing in this file was changed')]])
    const first = good(await sendBack(boss, 'xlsx', changed)), second = good(await sendBack(boss, 'xlsx', changed))
    expect([second['draft'], second['notes']]).toEqual([first['draft'], [saying('is here already')]])
    await settles(boss, id, idIn(first, 'draft'), eitherSide('draft'))
    const third = good(await sendBack(boss, 'xlsx', changed))
    expect([third['id'], third['draft'], third['notes']]).toEqual([id, undefined, [saying('came back before')]])
    expect(await cellsIn(boss, id, 'Sheet1!B4')).toEqual([[75]])
  })
  it('F08 F11 makes a new file of a file that is unknown, foreign or not to be opened, and says the same each time', async () => {
    const { boss, office, acme } = files, secret = await sheetWith(boss, 'Very secret name', plan, acme.id === '' ? '' : acme.shared), other = await company(office, 'bolt'), bytes = await given(boss, secret), cara = await joins(office, acme, 'cara')
    const unknown = inOffice(bytes, (text, path) => (path === 'docProps/custom.xml' ? text.replace(/g_[0-9A-Za-z]+/, 'g_0000000000000000000000') : text))
    const all = [await sendBack(other.boss, 'xlsx', bytes), await sendBack(cara, 'xlsx', bytes), await sendBack(boss, 'xlsx', unknown)].map(good)
    for (const reply of all) {
      expect(reply['id']).not.toBe(secret)
      expect([reply['existed'], reply['notes'], JSON.stringify(reply).includes('Very secret')]).toEqual([false, [saying('that we do not know, or that belongs to a file you cannot open')], false])
    }
    expect(new Set(all.map((r) => JSON.stringify(r['notes']))).size).toBe(1)
  })
  it('F11 makes a new file for somebody who may read and not change, from a clean copy that says nothing of comments', async () => {
    const { boss, office, acme } = files, vic = await joins(office, acme, 'vic', 'viewer'), id = await sheetWith(boss, 'Read by many', plan, acme.shared)
    await boss.edit(id, [{ edit: 'addComment', at: 'Sheet1!B2', text: 'Not for viewers' }])
    const clean = await given(vic, id), reply = good(await sendBack(vic, 'xlsx', inOffice(clean, typed(100, 101))))
    expect([reply['id'] === id, reply['existed'], reply['notes']]).toEqual([false, false, [saying('which you can open but not change')]])
    const back = good(await sendBack(boss, 'xlsx', inOffice(clean, typed(100, 102)))), draft = idIn(back, 'draft')
    expect(await settles(boss, id, draft, eitherSide('draft'))).toMatchObject({ status: 'merged' })
    expect((await boss.do('fetch', { id, what: 'comments' }))['comments']).toHaveLength(1)
    expect(await cellsIn(boss, id, 'Sheet1!B2:B5')).toEqual([[102], [250], [70], [422]])
  })
  it('F08 asks which copy it was when the mark is gone and a version was given out in two ways', async () => {
    const { boss, acme } = files, id = await sheetWith(boss, 'No mark', plan, acme.shared), full = await given(boss, id), numbers = await given(boss, id, { numbersOnly: true })
    const unmarked = (bytes: Uint8Array): Uint8Array => inOffice(bytes, (text, path) => (path === 'docProps/custom.xml' ? text.replace(/<property .*<\/property>/s, '') : typed(250, 251)(text, path)))
    expect(good(await sendBack(boss, 'xlsx', unmarked(full)))).toMatchObject({ existed: false })
    expect(await sendBack(boss, 'xlsx', unmarked(full), { cameFrom: { id, revision: 1 } })).toMatchObject({ refused: 'invalid', message: saying('"numbers"') })
    expect(await sendBack(boss, 'xlsx', unmarked(full), { cameFrom: { id, revision: 0 } })).toMatchObject({ refused: 'not_found' })
    const draft = idIn(good(await sendBack(boss, 'xlsx', unmarked(numbers), { cameFrom: { id, revision: 1, copy: 'numbers' } })), 'draft')
    await settles(boss, id, draft, eitherSide('draft'))
    expect((await boss.read(id, { place: 'Sheet1!B5' }))['cells']).toMatchObject([[{ value: 421, formula: '=SUM(B2:B4)' }]])
    expect(good(await sendBack(boss, 'xlsx', inOffice(full, typed(250, 252)), { asNew: true }))).toMatchObject({ existed: false })
  })
  it('T15 refuses the wrong type, a damaged file and an address that was used, and sends nothing twice', async () => {
    const { boss, acme } = files, id = await sheetWith(boss, 'Uploads', plan, acme.shared), bytes = await given(boss, id)
    expect(await sendBack(boss, 'docx', bytes)).toMatchObject({ refused: 'invalid' })
    expect(await sendBack(boss, 'xlsx', bytes.slice(0, bytes.length >> 1))).toMatchObject({ refused: 'invalid' })
    const broken = inOffice(bytes, (text, path) => (path.includes('worksheets/') ? text.replace('</sheetData>', '') : text))
    expect(await sendBack(boss, 'xlsx', broken)).toMatchObject({ refused: 'invalid' })
    expect(await boss.send('upload', { name: 'huge.xlsx', size: 100 * 1024 * 1024 + 1, changeId: boss.changeId() })).toMatchObject({ refused: 'invalid', message: saying('100 MB') })
    const address = await boss.do('upload', { name: 'one.xlsx', size: bytes.length }), put = async (body: Uint8Array): Promise<number> => (await fetch(idIn(address, 'url'), { method: 'PUT', body: new Uint8Array(body) })).status
    expect([await put(bytes), (await put(bytes)) >= 400]).toEqual([200, true])
    const from = await sent(boss, 'again.xlsx', inOffice(bytes, typed(100, 105))), wish = { type: 'spreadsheet', title: 'x', from, changeId: boss.changeId() }, [first, again] = [await boss.do('create', wish), await boss.do('create', wish)]
    expect([again['draft'], again['change']]).toEqual([first['draft'], first['change']])
  })
})
