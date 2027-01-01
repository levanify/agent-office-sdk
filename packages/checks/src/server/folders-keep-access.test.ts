import { giving, isRefusal } from '@office/core'
import { decks, documents, joinedTypes, picturePainter, spreadsheets, type Office, type Reply } from '@office/server'
import { loadFonts } from '@office/draw'
import { readFile } from 'node:fs/promises'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import {
  agentOf,
  company,
  whomOf,
  good,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url),
  Item = giving({ id: Schema.String, title: Schema.String, type: Schema.optional(Schema.String) })
describe('what a folder holds, and who may see it', () => {
  let place: Place, office: Office, acme: Company, boss: Caller
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    acme = await company(office, 'acme')
    boss = acme.boss
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const folder = async (title: string, into = acme.shared, who = boss): Promise<string> =>
    idIn(await who.do('create', { type: 'folder', title, in: into }))
  const inside = async (who: Caller, id: string): Promise<readonly string[]> =>
    listIn(await who.do('fetch', { id, what: 'items' }), 'items', Item)
      .map((i) => i.title)
      .sort()
  const shares = async (id: string, change: object): Promise<Reply> =>
    good(await boss.approve(await boss.send('share', { id, change, changeId: boss.changeId() })))
  const changes = (who: Caller, edit: Readonly<Record<string, unknown>>, where = acme.shared): Promise<Reply> =>
    who.edit(where, [edit])
  const undoes = (who: Caller, reply: Reply): Promise<Reply> => who.do('undo', { of: [idIn(reply, 'change')] })
  const hidden = async (title: string, into: string): Promise<string> => {
    const id = await boss.note(title, ['hidden'], into)
    await shares(id, { kind: 'restrict', on: true })
    return id
  }
  const sees = async (who: Caller, id: string): Promise<boolean> =>
    !isRefusal(await who.send('fetch', { id, what: 'outline' }))

  it('G03 holds a spreadsheet, a deck and a document in one folder, also when a type came later, and moves, renames and lists all of them alike', async () => {
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))),
      other = await makePlace(),
      painter = await picturePainter(fontFolder),
      kinds = ['spreadsheet', 'deck', 'document'] as const
    const early = openOffice(other, { types: [spreadsheets(fonts)], server: 'early' }),
      its = await company(early, 'many'),
      top = idIn(await its.boss.do('create', { type: 'folder', title: 'Deal', in: its.shared })),
      next = idIn(await its.boss.do('create', { type: 'folder', title: 'Closed deals', in: its.shared }))
    const first = idIn(await its.boss.do('create', { type: 'spreadsheet', title: 'spreadsheet', in: top }))
    expect(
      await its.boss.send('create', { type: 'deck', title: 'deck', in: top, changeId: its.boss.changeId() }),
    ).toMatchObject({ refused: 'unsupported' })
    await early.close()
    const late = openOffice(other, {
        types: [spreadsheets(fonts), decks(fonts), documents(fonts)],
        painter,
        server: 'late',
      }),
      who = its.boss.on(late)
    const ids = [
      first,
      ...(await Promise.all(
        kinds.slice(1).map(async (type) => idIn(await who.do('create', { type, title: type, in: top }))),
      )),
    ]
    const held = async (id: string) =>
      listIn(await who.do('fetch', { id, what: 'items' }), 'items', Item)
        .map((i) => `${i.title}, ${i.type}`)
        .toSorted()
    expect(await held(top)).toEqual(kinds.map((k) => `${k}, ${k}`).toSorted())
    const moved = await changes(who, { edit: 'moveItems', ids, in: next }, its.shared)
    expect([await held(top), await held(next)]).toEqual([[], kinds.map((k) => `${k}, ${k}`).toSorted()])
    await undoes(who, moved)
    for (const id of ids) await who.edit(id, [{ edit: 'rename', title: 'Same name for all' }])
    expect(await held(top)).toEqual(kinds.map((k) => `Same name for all, ${k}`).toSorted())
    await late.close()
    const again = openOffice(other, { types: await joinedTypes(fontFolder), server: 'again' })
    expect(listIn(await its.boss.on(again).do('fetch', { id: top, what: 'items' }), 'items', Item)).toHaveLength(3)
    await again.close()
    const back = openOffice(other, { types: [spreadsheets(fonts)], server: 'back' })
    expect(listIn(await its.boss.on(back).do('fetch', { id: top, what: 'items' }), 'items', Item)).toHaveLength(3)
    await back.close()
    await other.drop()
  }, 60_000)
  it('G04 makes the missing folders once, for the same request twice, for two agents at once, and beside a folder that is there', async () => {
    const one = await agentOf(boss),
      two = await agentOf(await joins(office, acme, 'gus', 'editor')),
      wish = (path: string, title = 'Models') => ({ type: 'folder', title, in: `${acme.shared}/${path}` })
    const same = { ...wish('Once/Deep/Deeper'), changeId: one.changeId() },
      first = good(await one.send('create', same)),
      second = good(await one.send('create', same))
    expect([second['id'], first['existed']]).toEqual([first['id'], false])
    const raced = await Promise.all(
      [one, two, one, two, one, two].map((who, n) =>
        who.do('create', wish(n % 2 === 0 ? 'Race/Deep/Deeper' : 'RACE/deep/Deeper')),
      ),
    )
    expect(new Set(raced.map((r) => r['id'])).size).toBe(1)
    expect(raced.filter((r) => r['existed'] === false)).toHaveLength(1)
    const part = await folder('Half'),
      deep = good(await two.send('create', { ...wish('half/New'), changeId: two.changeId() }))
    expect([await inside(boss, part), deep['existed']]).toEqual([['New'], false])
    expect((await inside(boss, acme.shared)).filter((t) => /^(once|race|half)$/i.test(t))).toEqual([
      'Half',
      'Once',
      expect.stringMatching(/^race$/i),
    ])
    const rows = await place.database.ask(
      "select lower(name) as name, count(*)::int as n from folder where lower(name) in ('deep', 'deeper') group by 1 order by 1",
    )
    expect(rows).toEqual([
      { name: 'deep', n: 2 },
      { name: 'deeper', n: 2 },
    ])
  })
  it('G05 keeps a restricted file restricted wherever it is moved, and shows a file to new people only after a yes', async () => {
    const ivy = await joins(office, acme, 'ivy', 'editor'),
      from = await folder('From'),
      to = await folder('To'),
      secret = await hidden('Payroll', from),
      other = good(await office.settings.addWorkspace(boss.key, 'Others', 'UTC')).id
    await joins(office, acme, 'out')
    await shares(other, { kind: 'give', to: whomOf(acme, 'out'), role: 'viewer' })
    const moved = await changes(boss, { edit: 'moveItems', ids: [secret], in: to })
    expect([await sees(ivy, secret), await inside(ivy, to), await inside(boss, to)]).toEqual([false, [], ['Payroll']])
    await undoes(boss, moved)
    expect([await sees(ivy, secret), await inside(ivy, from)]).toEqual([false, []])
    const open = await boss.note('Open plan', ['x'], from),
      refused = await ivy.tryEdit(acme.shared, [{ edit: 'moveItems', ids: [open, secret], in: to }]),
      unknown = await ivy.tryEdit(acme.shared, [{ edit: 'moveItems', ids: [open, 'a_missing'], in: to }])
    expect(
      isRefusal(refused) && isRefusal(unknown) ? [refused.refused, refused.message.replaceAll(secret, 'ID')] : refused,
    ).toEqual(isRefusal(unknown) ? [unknown.refused, unknown.message.replaceAll('a_missing', 'ID')] : unknown)
    expect([await inside(ivy, from), await inside(ivy, to)]).toEqual([['Open plan'], []])
    expect(await boss.tryEdit(acme.shared, [{ edit: 'moveItems', ids: [open], in: other }])).toMatchObject({
      refused: 'invalid',
    })
    const asked = good(
        await boss.send('share', { id: open, change: { kind: 'move', to: other }, changeId: boss.changeId() }),
      ),
      page = JSON.stringify(
        await office.settings.approval(boss.key, idIn(asked, 'approvalUrl').split('/').at(-1) ?? ''),
      )
    expect([asked['status'], page.includes('out'), await inside(boss, other)]).toEqual([
      'waiting_for_approval',
      true,
      [],
    ])
    good(await boss.approve(asked))
    await shares(secret, { kind: 'move', to: other })
    expect([await inside(boss, other), await sees(ivy, secret), await sees(ivy, open)]).toEqual([
      ['Open plan', 'Payroll'],
      false,
      false,
    ])
  })
  it('G05 removes and deletes a folder with a file that the person cannot see, says nothing of it, loses nothing, and brings it back with undo', async () => {
    const max = await joins(office, acme, 'max', 'editor'),
      around = await folder('Around'),
      empty = await folder('Looks empty', around),
      plain = await folder('Is empty', around),
      secret = await hidden('Salaries', empty),
      seen: string[] = []
    const says = (reply: object): void => {
      seen.push(JSON.stringify(reply))
    }
    expect(await inside(max, empty)).toEqual([])
    const removed = await changes(max, { edit: 'removeEmptyFolder', id: empty }),
      usual = await changes(max, { edit: 'removeEmptyFolder', id: plain })
    says(removed)
    expect(Object.keys(removed)).toEqual(Object.keys(usual))
    expect([
      numberIn(usual) - numberIn(removed),
      await inside(max, around),
      await inside(boss, around),
      await sees(max, secret),
      await sees(boss, secret),
    ]).toEqual([1, [], ['Salaries'], false, true])
    says(await undoes(max, removed))
    expect([await inside(max, around), await inside(boss, empty), await inside(boss, around)]).toEqual([
      ['Looks empty'],
      ['Salaries'],
      ['Looks empty'],
    ])
    await max.note('Seen by max', ['x'], empty)
    const asked = good(await max.send('delete', { id: empty, changeId: max.changeId() }))
    says(asked)
    says(await office.settings.approval(max.key, idIn(asked, 'approvalUrl').split('/').at(-1) ?? ''))
    const deleted = good(await max.approve(asked))
    says(deleted)
    expect([await inside(max, around), await inside(boss, around), await sees(boss, secret)]).toEqual([
      [],
      ['Salaries'],
      true,
    ])
    says(await undoes(max, deleted))
    expect([await inside(max, empty), await inside(boss, empty), await sees(max, secret)]).toEqual([
      ['Seen by max'],
      ['Salaries', 'Seen by max'],
      false,
    ])
    says(await max.do('fetch', { id: acme.shared, what: 'history' }))
    expect(seen.filter((s) => s.includes('Salaries') || s.includes(secret))).toEqual([])
  })
})
