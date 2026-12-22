import { readFile } from 'node:fs/promises'
import { boards, copyBoard, vector, type BoardEdit } from '@office/board'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts } from '@office/draw'
import { textOfBytes } from '@office/ooxml'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
const now = '2026-12-19T00:00:00Z'
function host() {
  let next = 0
  return {
    context: () => ({
      now,
      author: 'u_1',
      ids: { next: () => String(++next) },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
const settle = { now, fresh: 'no' } as const
const ask = { what: 'object', place: undefined, role: 'viewer', after: undefined, limit: 20 } as const
const flow = {
  edit: 'importFlow',
  x: 0,
  y: 0,
  source: 'flowchart LR; A[Draft] -->|review| B{Ready}; B --> C[Post]',
} satisfies BoardEdit
const er = {
  edit: 'importDiagram',
  x: 0,
  y: 300,
  source: 'erDiagram; CUSTOMER ||--o{ ORDER : places',
} satisfies BoardEdit
const uml = { ...er, source: 'classDiagram; Base <|-- Child; Child --> Account : owns', y: 550 }
const sequence = {
  edit: 'insertDiagram',
  kind: 'sequence',
  x: 0,
  y: 900,
  participants: [
    { key: 'a', label: 'Browser' },
    { key: 'b', label: 'Server' },
  ],
  relations: [
    { kind: 'message', label: 'Read', from: 'a', to: 'b' },
    { kind: 'message', from: 'b', to: 'a', label: 'Data' },
  ],
} satisfies BoardEdit
const imports = [flow, er, sequence]
function enabled(edit: string) {
  return boardFrames({ layout: true, allow: (name) => name === edit })
}
it('A02 T13 loads a flow on a host which announced only flow import and keeps other commands unavailable [cap:BO-15] [cap:CMD-BOARD-IMPORT-FLOW]', () => {
  const provider = enabled(flow.edit)
  const file = provider.open(provider.empty('Plan')),
    context = host().context()
  for (const command of imports)
    expect(boardFrames({ layout: true }).edits.some((e) => e.name === command.edit)).toBe(false)
  expect(file.request([flow], context, settle)).not.toHaveProperty('refusal')
  const saved = file.snapshotFor('viewer')
  expect(textOfBytes(saved)).not.toContain('flowchart')
  const restored = provider.open(saved)
  expect(restored.read(ask)).toMatchObject({
    objects: [
      { id: 'b_1', text: 'Draft' },
      { id: 'b_2', frame: { style: { preset: 'diamond' } } },
      { id: 'b_3' },
      { id: 'e_4', text: 'review', edge: { from: { id: 'b_1' }, to: { id: 'b_2' } } },
      { id: 'e_5' },
    ],
  })
  for (const command of [
    er,
    sequence,
    { edit: 'reconnectFrames', id: 'e_4', from: { id: 'b_1', side: 'right' }, to: { id: 'b_3', side: 'left' } },
    { ...flow, source: 'flowchart LR; A --> B; B --> A' },
  ]) {
    expect(restored.request([command], context, settle)).toHaveProperty('refusal')
    expect(restored.snapshotFor('viewer')).toEqual(saved)
  }
})
it('A02 T13 reports typed participants and directional sequence order after worker snapshot reopen [cap:BO-16] [cap:CMD-BOARD-INSERT-DIAGRAM]', () => {
  const provider = enabled(sequence.edit),
    file = provider.open(provider.empty('Exchange')),
    context = host().context()
  expect(file.request([sequence], context, settle)).not.toHaveProperty('refusal')
  const reopened = provider.open(file.snapshotFor('viewer'))
  expect(reopened.read(ask)).toMatchObject({
    objects: [
      { frame: { entity: 'sequence' } },
      { frame: { entity: 'sequence' } },
      { edge: { from: { id: 'b_1' }, to: { id: 'b_2' }, semantic: { kind: 'message', order: 0 } } },
      { edge: { from: { id: 'b_2' }, to: { id: 'b_1' }, semantic: { kind: 'message', order: 1 } } },
    ],
  })
  expect(reopened.read({ ...ask, place: 'e_3' })).toMatchObject({
    objects: [{ edge: { route: { label: { y: 960 } } } }],
  })
  expect(reopened.read({ ...ask, place: 'e_4' })).toMatchObject({
    objects: [{ edge: { route: { label: { y: 996 } } } }],
  })
})
it('A02 T13 keeps inheritance orientation and each ER cardinality across an independent copy [cap:BO-17] [cap:CMD-BOARD-IMPORT-DIAGRAM]', () => {
  const provider = enabled(er.edit),
    file = provider.open(provider.empty('Model')),
    context = host().context()
  expect(file.request([er, uml], context, settle)).not.toHaveProperty('refusal')
  let next = 20
  const copy = value(copyBoard(file.snapshotFor('viewer'), 'Copy', () => String(++next)))
  const restored = provider.open(copy)
  expect(restored.read(ask)).toMatchObject({
    objects: [
      { id: 'b_21', frame: { entity: 'er' } },
      { id: 'b_22', frame: { entity: 'er' } },
      { id: 'b_23', frame: { entity: 'class' } },
      { id: 'b_24', frame: { entity: 'class' } },
      { id: 'b_25', frame: { entity: 'class' } },
      { edge: { from: { id: 'b_21' }, to: { id: 'b_22' }, semantic: { kind: 'er', from: 'one', to: 'zeroOrMany' } } },
      { edge: { from: { id: 'b_24' }, to: { id: 'b_23' }, semantic: { kind: 'inheritance' } } },
      { edge: { semantic: { kind: 'association' } } },
    ],
  })
})
it('A08 protects an immutable hosted Board template against new connectors and graph imports [cap:BO-12] [cap:BO-15] [cap:BO-16] [cap:BO-17]', () => {
  const session = boards.create('Original', host())
  value(session.edit([flow]))
  let next = 10
  const bytes = value(copyBoard(value(session.save()), 'Template', () => String(++next), { tags: ['Review'] }))
  const provider = boardFrames({ layout: true, allow: () => true })
  const context = host().context()
  for (const command of [
    { edit: 'connectFrames', from: { id: 'b_11', side: 'top' }, to: { id: 'b_13', side: 'top' }, label: 'Extra' },
    ...imports,
  ]) {
    const file = provider.open(bytes)
    expect(file.request([command], context, settle)).toHaveProperty('refusal')
    expect(file.snapshotFor('viewer')).toEqual(bytes)
  }
})
it('F09 exports distinct semantic labels and two dashed sequence lifelines from an independently reopened Board [cap:BO-16] [cap:BO-17]', async () => {
  const session = boards.create('Source', host())
  value(session.edit([er, uml, sequence]))
  const saved = value(session.save()),
    other = value(boards.open(saved, host()))
  const fonts = await loadFonts((name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)))
  const xml = textOfBytes(value(vector(other.reader, { x: -20, y: 250, width: 760, height: 900 }, fonts)).bytes)
  expect(xml).toContain('0..*')
  expect(xml).toContain('inheritance')
  expect(xml.match(/stroke-dasharray=/g)).toHaveLength(2)
  expect(xml).toContain('Read')
  expect(xml).toContain('Data')
  expect(other.save()).toEqual(saved)
})
