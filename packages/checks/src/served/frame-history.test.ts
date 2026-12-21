import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'

const now = '2026-01-02T00:00:00Z'
const settle = { now, fresh: 'no' } as const
const item = { id: 'b_1', x: 5, y: 6, width: 7, height: 8, clip: true, label: 'First', locked: false, parent: null }
const creation = { edit: 'addFrame', version: 1, recorded: { kind: 'create', item } }

it('A08 requires stored Board creation to match the public frame input [cap:BO-02] [cap:WORK-K2]', () => {
  const provider = boardFrames(),
    empty = provider.empty('Board'),
    file = provider.open(empty)
  const rich = { ...creation, recorded: { kind: 'create', item: { ...item, id: 'b_2', hidden: true } } }
  expect(file.accept([creation, rich], settle)).toMatchObject({ refusal: { refused: 'invalid' } })
  expect(file.save()).toEqual(empty)
  expect(file.accept([creation], settle)).toHaveProperty('edits')
  expect(provider.open(file.save()).searchEntries()).toMatchObject([{ place: 'b_1', text: 'First' }])
})

it('P05 limits Board label history and undo to editors and owners [cap:BO-02] [cap:WORK-K2]', () => {
  const provider = boardFrames(),
    file = provider.open(provider.empty('Board'))
  const context = { now, author: 'u_1', ids: { next: () => '1' }, upload: () => undefined, linked: () => undefined }
  expect(file.accept([creation], settle)).toHaveProperty('edits')
  const changed = file.request([{ edit: 'renameFrame', id: 'b_1', label: 'Current' }], context, settle)
  if ('refusal' in changed) throw new Error(changed.refusal.message)
  for (const role of ['viewer', 'commenter'] as const) {
    expect(file.changeFor(changed, role)).toBe('open it again')
    expect(provider.open(file.snapshotFor(role)).searchEntries()).toMatchObject([{ text: 'Current' }])
  }
  for (const role of ['editor', 'owner'] as const) expect(file.changeFor(changed, role)).toEqual(changed)
  file.takeBack(changed)
  expect(file.searchEntries()).toMatchObject([{ text: 'First' }])
})
