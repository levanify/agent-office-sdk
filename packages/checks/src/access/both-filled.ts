import { good, idIn, numberIn, type Caller, type Company } from '../server/test-office.ts'

export async function fillEveryKind({ boss, shared }: Company, other: Caller): Promise<string> {
  const folder = idIn(await boss.do('create', { type: 'folder', title: 'Deals', in: shared })), id = await boss.note('Deal', ['one', 2], folder), target = await boss.note('Target', ['x'], folder)
  await boss.edit(target, [{ edit: 'insertLine', after: 'start', line: { from: id, address: 'total' } }])
  const draft = idIn(await other.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'drafted' } }], { draft: 'new' }), 'draft')
  await boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'changed' } }])
  await other.send('merge', { id, draft, baseRevision: numberIn(await other.read(id)), changeId: other.changeId() })
  good(await boss.send('delete', { id: target, changeId: boss.changeId() }))
  await boss.do('upload', { name: 'a.txt', size: 3 })
  await boss.do('download', { id, format: 'office' })
  await boss.do('restore', { id, revision: 1, baseRevision: numberIn(await boss.read(id)) })
  return id
}
