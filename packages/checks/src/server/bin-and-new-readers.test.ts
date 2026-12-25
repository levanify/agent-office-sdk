import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { isRefusal } from '@office/core'
import type { Office, Reply } from '@office/server'
import { openFiles, textsOf, type Files } from './changed-in-office.ts'
import {
  everybodyIn,
  agentOf,
  company,
  good,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  peopleOf,
  whomOf,
  isRemoved,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

describe('a file that was in the bin while its workspace got new readers', () => {
  let place: Place, office: Office, acme: Company, boss: Caller
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    acme = await company(office, 'acme')
    boss = acme.boss
  })
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const both = async (name: string) => {
    const space = good(await office.settings.addWorkspace(boss.key, name, 'UTC')).id,
      ben = await joins(office, acme, name.toLowerCase()),
      secret = await boss.note(`Secret ${name}`, [40, 2]),
      open = await boss.note(`Open ${name}`, ['Revenue'], space)
    await boss.edit(open, [{ edit: 'insertLine', after: 'L1', line: { from: secret, address: 'total' } }])
    const gives = {
      id: space,
      change: { kind: 'give', to: whomOf(acme, name.toLowerCase()), role: 'viewer' },
    }
    return { space, ben, open, gives }
  }
  const comesBack = (way: string, open: string, gone: Reply) =>
    way === 'restore'
      ? boss.send('restore', { id: open, baseRevision: 2, changeId: boss.changeId() })
      : boss.send('undo', { of: [idIn(gone, 'change')], changeId: boss.changeId() })
  const toBin = async (id: string) => good(await boss.approve(await boss.do('delete', { id })))

  it.each(['restore', 'undo'])(
    'L03 T09 asks before a number of a private file comes back with it by %s',
    async (way) => {
      const { ben, open, gives } = await both(`Asked${way}`),
        gone = await toBin(open)
      good(await boss.approve(await boss.do('share', gives)))
      const back = await comesBack(way, open, gone)
      expect(back).toMatchObject({ status: 'waiting_for_approval' })
      expect(isRefusal(await ben.send('fetch', { id: open, what: 'content' }))).toBe(true)
      expect(isRefusal(await ben.send('download', { id: open, format: 'office' }))).toBe(true)
      good(await boss.approve(back))
      expect(await ben.lines(open)).toEqual(['Revenue', '42'])
    },
  )
  it('L03 T09 asks for a file that comes back with its folder [cap:ACTION-UNDO]', async () => {
    const { ben, space, open, gives } = await both('Folder')
    const revision = async () => numberIn(await boss.do('fetch', { id: space, what: 'items' }))
    const folder = listIn(
      await boss.edit(space, [{ edit: 'addFolder', name: 'Inside' }]),
      'made',
      z.looseObject({ id: z.string() }),
    )[0]?.id
    if (folder === undefined) throw new Error('No folder was made')
    await boss.edit(space, [{ edit: 'moveItems', ids: [open], in: folder }])
    await toBin(folder)
    good(await boss.approve(await boss.do('share', gives)))
    const back = await boss.send('restore', { id: folder, baseRevision: await revision(), changeId: boss.changeId() })
    expect(back).toMatchObject({ status: 'waiting_for_approval' })
    good(await boss.approve(back))
    expect(await ben.lines(open)).toEqual(['Revenue', '42'])
  })
  it.each(['restore', 'undo'])('T09 asks nothing by %s when nobody was let in meanwhile', async (way) => {
    const { open } = await both(`Quiet${way}`),
      gone = await toBin(open)
    expect(await comesBack(way, open, gone)).toMatchObject({ status: 'done' })
    expect(await boss.lines(open)).toEqual(['Revenue', '42'])
  })
  it('L03 T09 asks when somebody joined a group that could open the workspace before [cap:ACTION-UNDO]', async () => {
    const { space, ben, open } = await both('Team')
    const { person, organisation } = good(await office.settings.me(ben.key)),
      team = peopleOf(office).group('Readers', organisation.id, person.id)
    await isRemoved(boss, ben)
    good(await boss.approve(await boss.do('share', { id: space, change: { kind: 'give', to: team, role: 'viewer' } })))
    const gone = await toBin(open)
    peopleOf(office).join(person.id, organisation.id)
    expect(await comesBack('restore', open, gone)).toMatchObject({ status: 'waiting_for_approval' })
    expect(isRefusal(await ben.send('fetch', { id: open, what: 'content' }))).toBe(true)
  })
  it('L03 T09 asks when somebody joined an organisation whose members can all open the workspace [cap:ACTION-UNDO]', async () => {
    const { space, open } = await both('Everyone')
    good(
      await boss.approve(
        await boss.do('share', { id: space, change: { kind: 'give', to: everybodyIn(acme), role: 'viewer' } }),
      ),
    )
    const gone = await toBin(open)
    const zoe = await joins(office, acme, 'zoe')
    expect(await comesBack('restore', open, gone)).toMatchObject({ status: 'waiting_for_approval' })
    expect(isRefusal(await zoe.send('fetch', { id: open, what: 'content' }))).toBe(true)
  })
  it('L03 T09 treats an agent as it treats a person, and brings the file back once with one answer [cap:ACTION-UNDO]', async () => {
    const { ben, open, gives } = await both('Agents'),
      mine = await agentOf(boss),
      his = await agentOf(ben)
    await toBin(open)
    good(await boss.approve(await boss.do('share', gives)))
    const back = await mine.send('restore', { id: open, baseRevision: 2, changeId: mine.changeId() })
    expect(back).toMatchObject({ status: 'waiting_for_approval' })
    expect(await mine.approve(back)).toMatchObject({ refused: 'not_allowed' })
    for (const reader of [ben, his]) {
      expect(isRefusal(await reader.send('fetch', { id: open, what: 'content' }))).toBe(true)
      expect(isRefusal(await reader.send('download', { id: open, format: 'office' }))).toBe(true)
    }
    expect(good(await boss.approve(back))).toMatchObject({ status: 'done' })
    expect(await boss.approve(back)).toMatchObject({ refused: 'invalid' })
    expect(await his.lines(open)).toEqual(['Revenue', '42'])
  })
})

describe('what comes back with a file after the question', () => {
  let files: Files
  beforeAll(async () => {
    files = await openFiles()
  }, 90_000)
  afterAll(async () => {
    await files.close()
  }, 60_000)

  it('L03 T09 brings back its folder, comments, links and history [cap:ACTION-UNDO]', async () => {
    const { boss, office, acme } = files,
      space = good(await office.settings.addWorkspace(boss.key, 'Whole', 'UTC')).id,
      ben = await joins(office, acme, 'whole'),
      model = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Private model' })),
      deck = idIn(await boss.do('create', { type: 'deck', title: 'Results', in: space }))
    await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Revenue', 4242]] }])
    await boss.edit(deck, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Revenue REV' },
      { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: 'REV' }, artifact: model, address: 'Sheet1!B1' },
      { edit: 'addComment', at: 'Slide 1/Title 1', text: 'Checked' },
    ])
    const folder = listIn(
      await boss.edit(space, [{ edit: 'addFolder', name: 'Inside' }]),
      'made',
      z.looseObject({ id: z.string() }),
    )[0]?.id
    await boss.edit(space, [{ edit: 'moveItems', ids: [deck], in: folder }])
    const parts = async () => ({
      listed: listIn(
        await boss.do('fetch', { id: folder, what: 'items' }),
        'items',
        z.looseObject({ id: z.string() }),
      ).map((item) => item.id),
      comments: (await boss.do('fetch', { id: deck, what: 'comments' }))['comments'],
      changes: (await boss.do('fetch', { id: deck, what: 'history' }))['changes'],
      text: await textsOf(boss, deck),
      links: listIn(await boss.do('fetch', { id: deck, what: 'trace', only: 'linked' }), 'sources', z.unknown()),
    })
    const before = await parts()
    expect(before.listed).toEqual([deck])
    expect(before.comments).toHaveLength(1)
    good(await boss.approve(await boss.do('delete', { id: deck })))
    const to = whomOf(acme, 'whole')
    good(await boss.approve(await boss.do('share', { id: space, change: { kind: 'give', to, role: 'viewer' } })))
    const back = await boss.do('restore', { id: deck, baseRevision: numberIn(await boss.do('fetch', { id: model })) })
    expect(back).toMatchObject({ status: 'waiting_for_approval' })
    expect(isRefusal(await ben.send('fetch', { id: deck, what: 'content' }))).toBe(true)
    good(await boss.approve(back))
    expect(await parts()).toEqual(before)
    expect((await textsOf(ben, deck)).join(' ')).toContain('4242')
  }, 120_000)
})
