import { expect, it } from 'vitest'
import { selectedItems, selectedEdits, requestAbout } from './selection-chat.ts'
const selected = { id: 'b_2', place: 'b_2', text: 'Heading', kind: 'frame', frame: { locked: false, parent: null } }
const read = (objects: readonly unknown[], place = 'b_2') => selectedItems({ type: 'board', objects }, place)
it('U03 treats locked Board labels as read only and refuses ambiguous or hidden objects [cap:CHAT-INSPECT]', () => {
  expect(() => read([{ ...selected, frame: { ...selected.frame, locked: true } }])).not.toThrow()
  const locked = read([{ ...selected, frame: { ...selected.frame, locked: true } }])
  expect(locked).toEqual([{ at: 'b_2', kind: 'frame', value: 'Heading', writable: false }])
  expect(() => selectedEdits(locked, [{ index: 0, value: 'New' }])).toThrow()
  for (const objects of [
    [],
    [selected, selected],
    [{ ...selected, id: 'b_3' }],
    [{ ...selected, place: 'b_3' }],
    [{ ...selected, kind: 'note' }],
    [{ ...selected, frame: { locked: false, hidden: true, parent: null } }],
    [{ ...selected, text: 'x'.repeat(24001) }],
  ])
    expect(() => read(objects)).toThrow()
  expect(() => read([selected], 'b_3')).toThrow()
  expect(() => read([{ ...selected, id: 'b_2!', place: 'b_2!' }], 'b_2!')).toThrow()
})
it('U03 binds a Board rename to its selected ID and rejects other operations [cap:CHAT-EDIT]', () => {
  expect(() => read([selected])).not.toThrow()
  const items = read([selected])
  const rename = { index: 0, value: 'New' }
  expect(selectedEdits(items, [rename])).toEqual([{ edit: 'renameFrame', id: 'b_2', label: 'New' }])
  expect(JSON.stringify(requestAbout('Rename this', 'edit', items))).not.toContain('b_2')
  for (const changes of [
    [rename, rename],
    [{ index: 1, value: 'No' }],
    [{ index: 0, value: '  ' }],
    [{ index: 0, value: false }],
    [{ index: 0, value: 42 }],
  ])
    expect(() => selectedEdits(items, changes)).toThrow()
})
