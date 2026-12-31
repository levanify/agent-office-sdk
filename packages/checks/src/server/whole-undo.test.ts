import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import type { Office, Reply } from '@office/server'
import {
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

describe('an undo is one whole', () => {
  let place: Place, office: Office, acme: Company
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const folderIn = async (who: Caller, title: string, into = acme.shared): Promise<string> =>
    idIn(await who.do('create', { type: 'folder', title, in: into }))
  const Items = giving({ id: Schema.String, title: Schema.String })
  const namesIn = async (who: Caller, id: string): Promise<readonly string[]> =>
    listIn(await who.do('fetch', { id, what: 'items' }), 'items', Items).map((i) => i.title)
  const look = async (who: Caller, id: string, more: Readonly<Record<string, unknown>> = {}) => {
    const reply = await who.do('fetch', { id, what: 'items', ...more })
    return { request: idIn(reply, 'request'), seen: [idIn(reply, 'seen')], baseRevision: numberIn(reply) }
  }
  const renames = async (
    who: Caller,
    workspace: string,
    id: string,
    name: string,
    request?: string,
  ): Promise<Reply> => {
    const basis = await look(who, workspace, request === undefined ? {} : { request, seen: [`${request}.1`] })
    return who.do('edit', { id: workspace, ...basis, edits: [{ edit: 'renameFolder', id, name }] })
  }
  const undoes = (who: Caller, of: readonly string[]) => who.send('undo', { of, changeId: who.changeId() })

  it('E08 takes back two names that one request gave to one folder', async () => {
    const { boss } = acme,
      id = await folderIn(boss, 'First name'),
      one = await renames(boss, acme.shared, id, 'Second name'),
      request = idIn(one, 'request')
    await renames(boss, acme.shared, id, 'Third name', request)
    const back = good(await undoes(boss, [request]))
    expect(back).toMatchObject({ status: 'done' })
    expect(await namesIn(boss, acme.shared)).toContain('First name')
    good(await undoes(boss, [idIn(back, 'change')]))
    expect(await namesIn(boss, acme.shared)).toContain('Third name')
    good(await undoes(boss, [request]))
    expect(await namesIn(boss, acme.shared)).toContain('First name')
  })
  it('E08 leaves a folder alone when somebody else named it between two changes of one request', async () => {
    const { boss } = acme,
      ann = await joins(office, acme, 'ann', 'editor'),
      id = await folderIn(boss, 'Between one'),
      one = await renames(boss, acme.shared, id, 'Between two'),
      request = idIn(one, 'request')
    await renames(ann, acme.shared, id, 'Name by ann')
    await renames(boss, acme.shared, id, 'Between three', request)
    expect(await undoes(boss, [request])).toMatchObject({ refused: 'changed_since' })
    expect(await namesIn(boss, acme.shared)).toContain('Between three')
  })
  it('E08 E20 takes back nothing of a request when the person may not open a part of it any more', async () => {
    const { boss } = acme,
      other = good(await office.settings.addWorkspace(boss.key, 'Other', 'UTC')).id,
      ken = await joins(office, acme, 'ken', 'editor')
    good(
      await boss.approve(
        await boss.send('share', {
          id: other,
          change: { kind: 'give', to: whomOf(acme, 'ken'), role: 'editor' },
          changeId: boss.changeId(),
        }),
      ),
    )
    const folder = await folderIn(boss, 'Named', other),
      id = await boss.note('Half', ['a'], acme.shared),
      done = await ken.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'by ken' } }]),
      request = idIn(done, 'request')
    await renames(ken, other, folder, 'Named by ken', request)
    good(
      await boss.approve(
        await boss.send('share', {
          id: other,
          change: { kind: 'remove', from: whomOf(acme, 'ken') },
          changeId: boss.changeId(),
        }),
      ),
    )
    const refused = await undoes(ken, [request])
    expect(refused).toMatchObject({ refused: 'not_allowed' })
    expect(JSON.stringify(refused)).not.toContain('Named')
    expect([await boss.lines(id), await namesIn(boss, other)]).toEqual([['by ken'], ['Named by ken']])
  })
  it('K33 moves nothing back when the person can no longer see one of the files, and says the same as about something that does not exist', async () => {
    const { boss } = acme,
      hidden = good(await office.settings.addWorkspace(boss.key, 'Hidden', 'UTC')).id,
      mia = await joins(office, acme, 'mia', 'editor'),
      from = await folderIn(boss, 'From here'),
      to = await folderIn(boss, 'To there')
    const open = await boss.note('Open file', [1], from),
      secret = await boss.note('Secret file', [2], from),
      third = await boss.note('Third file', [3], from)
    const moved = await mia.edit(acme.shared, [{ edit: 'moveItems', ids: [open, secret], in: to }]),
      later = await mia.edit(acme.shared, [{ edit: 'moveItems', ids: [third], in: to }])
    good(
      await boss.approve(
        await boss.send('share', { id: secret, change: { kind: 'move', to: hidden }, changeId: boss.changeId() }),
      ),
    )
    expect(await mia.send('fetch', { id: secret, what: 'outline' })).toMatchObject({ refused: 'not_found' })
    const unknown = await undoes(mia, ['h_missing']),
      one = idIn(moved, 'change'),
      two = idIn(later, 'change')
    expect(unknown).toMatchObject({ refused: 'not_found' })
    for (const of of [[one], [one, two], [two, one], [idIn(moved, 'request')]])
      expect(await undoes(mia, of)).toEqual(unknown)
    expect([await namesIn(boss, from), await namesIn(boss, to), await namesIn(boss, hidden)]).toEqual([
      [],
      ['Open file', 'Third file'],
      ['Secret file'],
    ])
    good(await undoes(mia, [two]))
    expect(await namesIn(boss, from)).toEqual(['Third file'])
  })
  it('K33 moves nothing back when one of the files was restricted, and brings a hidden file back with its folder', async () => {
    const { boss } = acme,
      noa = await joins(office, acme, 'noa', 'editor'),
      from = await folderIn(boss, 'Before'),
      to = await folderIn(boss, 'After')
    const open = await noa.note('Everybody', [1], from),
      secret = await boss.note('Only some', [2], from),
      moved = await noa.edit(acme.shared, [{ edit: 'moveItems', ids: [open, secret], in: to }])
    good(
      await boss.approve(
        await boss.send('share', { id: secret, change: { kind: 'restrict', on: true }, changeId: boss.changeId() }),
      ),
    )
    expect(await namesIn(noa, to)).toEqual(['Everybody'])
    const unknown = await undoes(noa, ['h_missing'])
    for (const of of [idIn(moved, 'change'), idIn(moved, 'request')]) expect(await undoes(noa, [of])).toEqual(unknown)
    expect([await namesIn(boss, from), await namesIn(boss, to)]).toEqual([[], ['Everybody', 'Only some']])
    good(await noa.approve(await noa.send('delete', { id: to, changeId: noa.changeId() })))
    expect(await namesIn(boss, acme.shared)).toContain('Only some')
    await noa.do('restore', { id: to, baseRevision: 0 })
    expect([await namesIn(noa, to), await namesIn(boss, to)]).toEqual([['Everybody'], ['Everybody', 'Only some']])
  })
  it('E08 takes back 45 changes in 45 files together, and merges a draft over all of them', async () => {
    const { boss } = acme,
      ids: string[] = [],
      changes: string[] = []
    for (let n = 0; n < 45; n++) {
      const id = await boss.note(`Many ${n}`, ['before'], acme.shared)
      ids.push(id)
      changes.push(idIn(await boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'after' } }]), 'change'))
    }
    const all = async (): Promise<ReadonlySet<string | undefined>> =>
      new Set(await Promise.all(ids.map(async (id) => (await boss.lines(id))[0])))
    good(await undoes(boss, changes))
    expect(await all()).toEqual(new Set(['before']))
    const [first = '', ...rest] = ids,
      draft = idIn(
        await boss.edit(first, [{ edit: 'setLine', at: 'L1', to: { text: 'drafted' } }], { draft: 'new' }),
        'draft',
      )
    for (const id of rest)
      await boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'drafted' } }], { draft, baseRevision: 0 })
    expect(await boss.do('merge', { id: first, draft, baseRevision: 3 })).toMatchObject({ status: 'merged' })
    expect(await all()).toEqual(new Set(['drafted']))
  }, 900_000)
  it('E07 goes back to the right version however often it went back before', async () => {
    const { boss } = acme,
      id = await boss.note('Back and forth', ['A'], acme.shared),
      said = new Map([
        [1, 'A'],
        [2, 'B'],
        [3, 'C'],
      ])
    for (const text of ['B', 'C']) await boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text } }])
    let at = 3
    for (const revision of [1, 1, 2, 1, 3, 2, 5, 1]) {
      at = numberIn(await boss.do('restore', { id, revision, baseRevision: at }))
      said.set(at, said.get(revision) ?? '')
      expect([revision, await boss.lines(id)]).toEqual([revision, [said.get(revision)]])
    }
    let turn = 7
    const next = (most: number): number => {
      turn = (turn * 1_103_515_245 + 12_345) % 2_147_483_648
      return Math.floor((turn / 2_147_483_648) * most)
    }
    for (let n = 0; n < 40; n++) {
      const kind = next(4),
        revision = 1 + next(at - 1),
        before = said.get(at - 1) ?? ''
      if (kind === 0) await boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: `own ${n}` } }])
      else if (kind === 1)
        await boss.do('undo', {
          of: [
            listIn(
              await boss.do('fetch', { id, what: 'history', limit: 1 }),
              'changes',
              Schema.Struct({ id: Schema.String }),
            )[0]?.id ?? '',
          ],
        })
      else await boss.do('restore', { id, revision, baseRevision: at })
      at += 1
      said.set(at, kind === 0 ? `own ${n}` : kind === 1 ? before : (said.get(revision) ?? ''))
      expect([n, kind, revision, await boss.lines(id)]).toEqual([n, kind, revision, [said.get(at)]])
    }
  })
  it('E07 refuses a version before the first one', async () => {
    const { boss } = acme,
      id = await boss.note('No such past', ['A'], acme.shared)
    expect(await boss.send('restore', { id, revision: -1, baseRevision: 1, changeId: boss.changeId() })).toMatchObject({
      refused: 'invalid',
    })
    expect(
      await boss.tryEdit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'B' } }], { draft: 'new', baseRevision: -1 }),
    ).toMatchObject({ refused: 'invalid' })
    expect(await boss.lines(id)).toEqual(['A'])
  })
})
