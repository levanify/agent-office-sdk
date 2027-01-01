import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import {
  agentOf,
  company,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  saying,
  type Company,
  type Place,
} from './test-office.ts'
import { Schema } from 'effect'
import type { Office, Reply } from '@office/server'

describe('folders', () => {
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
  const items = (reply: Reply): readonly string[] => {
    return listIn(reply, 'items', Schema.Struct({ title: Schema.String })).map((i) => i.title)
  }
  const inside = async (id: string) => items(await acme.boss.do('fetch', { id, what: 'items' }))

  it('C01 makes missing folders for a folder, and never for a file', async () => {
    const made = await acme.boss.do('create', { type: 'folder', title: 'Models', in: `${acme.shared}/Deals/Acme` }),
      again = await acme.boss.do('create', { type: 'folder', title: 'MODELS', in: `${acme.shared}/deals/acme` })
    expect([made['existed'], again['existed'], again['id']]).toEqual([false, true, made['id']])
    expect(
      await acme.boss.send('create', {
        type: 'document',
        title: 'x',
        in: `${acme.shared}/Deals/Acne`,
        changeId: acme.boss.changeId(),
      }),
    ).toMatchObject({ refused: 'not_found', message: saying('Acme') })
    expect(await acme.boss.send('undo', { of: [idIn(again, 'change')], changeId: acme.boss.changeId() })).toMatchObject(
      { refused: 'invalid' },
    )
    expect(await inside(acme.shared)).toEqual(['Deals'])
  })
  it('C02 moves, renames and empties folders, and takes each of them back', async () => {
    const agent = await agentOf(acme.boss),
      a = idIn(await agent.do('create', { type: 'folder', title: 'A', in: acme.shared })),
      b = idIn(await agent.do('create', { type: 'folder', title: 'B', in: acme.shared })),
      file = await agent.note('File', [1], a)
    const change = async (edit: Readonly<Record<string, unknown>>) => agent.tryEdit(acme.shared, [edit])
    const moved = await change({ edit: 'moveItems', ids: [file], in: b })
    expect([moved, await inside(a), await inside(b)]).toMatchObject([{ status: 'done' }, [], ['File']])
    expect(await change({ edit: 'removeEmptyFolder', id: b })).toMatchObject({ refused: 'invalid' })
    expect(await change({ edit: 'moveItems', ids: [b], in: b })).toMatchObject({ refused: 'invalid' })
    expect(await change({ edit: 'renameFolder', id: b, name: 'a' })).toMatchObject({
      refused: 'invalid',
      message: saying('already'),
    })
    expect(await change({ edit: 'renameFolders', id: b, name: 'C' })).toMatchObject({
      refused: 'invalid',
      message: saying('renameFolder'),
    })
    expect(await change({ edit: 'removeEmptyFolder', id: a })).toMatchObject({ status: 'done' })
    if (isRefusal(moved)) throw new Error(moved.message)
    expect(await agent.send('undo', { of: [idIn(moved, 'change')], changeId: agent.changeId() })).toMatchObject({
      refused: 'invalid',
    })
    const renamed = await change({ edit: 'renameFolder', id: b, name: 'Bee' })
    expect(await inside(acme.shared)).toContain('Bee')
    if (isRefusal(renamed)) throw new Error(renamed.message)
    await agent.do('undo', { of: [idIn(renamed, 'change')] })
    expect(await inside(acme.shared)).toContain('B')
  })
  it('C03 lets two people move things at once without losing or doubling any', async () => {
    const lou = await joins(office, acme, 'lou', 'editor'),
      one = idIn(await acme.boss.do('create', { type: 'folder', title: 'One', in: acme.shared })),
      two = idIn(await acme.boss.do('create', { type: 'folder', title: 'Two', in: one })),
      file = await acme.boss.note('Pulled', [1], one)
    const results = await Promise.all([
      acme.boss.tryEdit(acme.shared, [{ edit: 'moveItems', ids: [file], in: two }]),
      lou.tryEdit(acme.shared, [{ edit: 'moveItems', ids: [file] }]),
      lou.tryEdit(acme.shared, [{ edit: 'moveItems', ids: [one], in: two }]),
    ])
    expect(isRefusal(results[2])).toBe(true)
    const found = await place.database.ask('select folder_id from artifact where id = $1', [file])
    expect(found).toHaveLength(1)
    expect((await acme.boss.do('fetch', { id: acme.shared, what: 'history' }))['changes']).toBeDefined()
  })
  it('C04 renames a file, lists a long folder page by page, and moves a file to another workspace only with a yes', async () => {
    const folder = idIn(await acme.boss.do('create', { type: 'folder', title: 'Many', in: acme.shared })),
      file = await acme.boss.note('n0', [1], folder)
    for (let n = 1; n < 7; n++) await acme.boss.note(`n${n}`, [], folder)
    await acme.boss.edit(file, [{ edit: 'rename', title: 'z' }])
    const first = await acme.boss.do('fetch', { id: folder, what: 'items', limit: 4 }),
      second = await acme.boss.do('fetch', { id: folder, what: 'items', limit: 4, after: idIn(first, 'next') })
    expect([...items(first), ...items(second)]).toEqual(['n1', 'n2', 'n3', 'n4', 'n5', 'n6', 'z'])
    const other = await office.settings.addWorkspace(acme.boss.key, 'Other', 'UTC')
    if (isRefusal(other)) throw new Error(other.message)
    const asked = await acme.boss.send('share', {
      id: file,
      change: { kind: 'move', to: other.id },
      changeId: acme.boss.changeId(),
    })
    expect(await inside(other.id)).toEqual([])
    expect(await acme.boss.approve(asked)).toMatchObject({ status: 'done' })
    expect([await inside(other.id), (await inside(folder)).includes('z')]).toEqual([['z'], false])
    expect(numberIn(await acme.boss.read(file))).toBe(1)
  })
})
