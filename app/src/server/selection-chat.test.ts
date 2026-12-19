import { expect, it } from 'vitest'
import { requestAbout, selectedItems, selectedEdits } from './selection-chat.ts'

const sheet = { type: 'spreadsheet', range: "'Private budget'!Z2:AA3", cells: [[{ state: 'typed', value: 'Old' }, { state: 'typed', value: 52 }], [{ state: 'empty' }, { state: 'calculated', value: 135, formula: '=52+83' }]] }
const asked = { selection: { file: 'file-id', place: sheet.range, revision: 3 }, text: 'Make the cost 62' }
it('U05 sends only selected values to OpenAI and keeps addresses and agent credentials local', () => {
  const data = JSON.stringify(requestAbout(asked.text, 'read', selectedItems(sheet)))
  expect(data).toContain('135')
  expect(data).not.toMatch(/Private budget|file-id|=52\+83|AA3/)
})
it('U03 uses the actual selected cell and refuses a repeated index, a formula or a change outside it', () => {
  const items = selectedItems(sheet), change = { index: 1, value: 62 }
  expect(selectedEdits(items, [change])).toEqual([{ edit: 'setCells', at: "'Private budget'!AA2", values: [[62]] }])
  for (const changes of [[change, change], [{ ...change, index: 4 }], [{ ...change, index: 3 }], [{ ...change, value: '=A1' }]]) expect(() => selectedEdits(items, changes)).toThrow()
  expect(() => selectedItems({ ...sheet, next: 'next' })).toThrow()
})
it('U03 revises only the paragraph or slide shape read from Office', () => {
  for (const [type, kind, place] of [['document', 'paragraph', 'paragraph 1'], ['deck', 'title', 'Slide 1/Title 1']] as const) {
    const items = selectedItems({ type, text: [{ kind, place, text: 'Launch' }] })
    expect(selectedEdits(items, [{ index: 0, value: 'Opening day' }])).toEqual([{ edit: 'setText', at: place, text: 'Opening day' }])
    expect(() => selectedEdits(items, [{ index: 0, value: 2 }])).toThrow()
  }
})

it('U05 excludes speaker notes and checks selection size before sharing', () => {
  const part = { place: 'Slide 1/Title 1', text: 'Title', kind: 'title' }
  expect(selectedItems({ type: 'deck', text: [part, { ...part, kind: 'speaker notes', text: 'Draft' }] })).toHaveLength(1)
  expect(() => selectedItems({ type: 'deck', text: Array.from({ length: 201 }, () => part) })).toThrow()
  expect(() => selectedItems({ type: 'deck', text: [{ ...part, text: 'A'.repeat(24_001) }] })).toThrow()
})
