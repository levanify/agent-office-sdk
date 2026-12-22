import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { company, idIn, listIn, makePlace, openOffice } from './test-office.ts'

it('A02 A07 remaps frame links only on independent Board copies and keeps same-file reads stable [cap:BO-07]', async () => {
  const place = await makePlace(),
    service = openOffice(place, { types: [boardFrames()] })
  try {
    const { boss } = await company(service, 'boards')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Source' }))
    const frame = { edit: 'addFrame', label: 'Root', x: 100, y: 50, width: 300, height: 180, clip: true }
    await boss.edit(id, [frame, { ...frame, label: 'Child', x: 110, y: 60, width: 80, height: 40 }])
    const items = async (key: string) =>
      listIn(
        await boss.read(key, { what: 'outline' }),
        'outline',
        z.object({ id: z.string(), parent: z.string().optional() }),
      )
    const [a, b] = await items(id)
    if (!a || !b) throw Error('Missing source')
    await boss.edit(id, [{ edit: 'reparentFrame', id: b.id, parent: a.id }])
    const source = await items(id)
    const copy = idIn(await boss.do('create', { type: 'board', from: id, title: 'Branch' }))
    const [root, child] = await items(copy)
    if (!root || !child) throw Error('Missing clone')
    expect(new Set([a.id, b.id, root.id, child.id]).size).toBe(4)
    expect(child.parent).toBe(root.id)
    expect(await items(copy)).toEqual([root, child])
    expect(await items(id)).toEqual(source)
  } finally {
    await service.close()
    await place.drop()
  }
})

it('A02 A07 accepts template metadata only for an installed Board copied from a Board file [cap:BO-07] [cap:BO-07-EXT]', async () => {
  const place = await makePlace(),
    service = openOffice(place, { types: [boardFrames()] })
  try {
    const { boss } = await company(service, 'boards')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Source' }))
    const publish = { type: 'board', title: 'Plan', boardTemplate: { tags: ['A', ' B '] } }
    for (const variant of [
      {},
      { from: 'up_1' },
      { type: 'folder', from: id },
      { from: id, asNew: false },
      { from: id, cameFrom: { id, revision: 0 } },
      { from: id, boardTemplate: { tags: ['   '] } },
      { from: id, boardTemplate: { tags: ['a'.repeat(65)] } },
      { from: id, boardTemplate: { tags: Array.from({ length: 33 }, () => 'tag') } },
    ]) {
      expect(await boss.send('create', { ...publish, ...variant, changeId: boss.changeId() })).toMatchObject({
        refused: 'invalid',
      })
    }
    const reply = await boss.send('create', { ...publish, from: id, changeId: boss.changeId() })
    expect(reply).toMatchObject({ status: 'done', type: 'board' })
  } finally {
    await service.close()
    await place.drop()
  }
})
