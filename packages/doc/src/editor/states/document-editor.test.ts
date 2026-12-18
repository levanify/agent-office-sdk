import { describe, expect, it } from 'vitest'
import { documentEditor, questionShown } from './document-editor.ts'
import { dragging, widthsAfter } from './dragging.ts'

const box = { x: 100, y: 100, width: 200, height: 100 }
describe('what a person is doing with a document', () => {
  it('W08 keeps every refused text until somebody answers, the oldest first', () => {
    const one = { kind: 'notSaved', place: 'k_1', text: 'plums', why: 'refused', message: 'No' } as const
    const asked = documentEditor.step(documentEditor.step(documentEditor.start(undefined), { kind: 'ask', question: one }), { kind: 'ask', question: { ...one, text: 'pears' } })
    expect(questionShown(asked)).toMatchObject({ text: 'plums' })
    expect(questionShown(documentEditor.step(asked, { kind: 'answered', id: 2 }))).toMatchObject({ text: 'plums' })
    expect(questionShown(documentEditor.step(asked, { kind: 'answered', id: 1 }))).toMatchObject({ text: 'pears' })
  })
  it('W08 says once that a change of one turn was lost', () => {
    const lost = { kind: 'lost', turn: 4, says: 'Type', text: '', message: 'Gone' } as const, once = documentEditor.step(documentEditor.start(undefined), { kind: 'ask', question: lost })
    expect(documentEditor.step(once, { kind: 'ask', question: lost })).toBe(once)
  })
  it('W03 moves a border between two columns without changing the width of the table, and never closes a column', () => {
    const start = dragging.start({ kind: 'column', table: 'k_1', page: 0, column: 0, widths: [100, 60, 80], room: 300, from: 200, by: 0 }), far = dragging.step(start, { kind: 'to', x: 500, y: 0 })
    if (far.kind !== 'column') throw new Error('It drags a column')
    expect(widthsAfter(far)).toEqual([142, 18, 80])
  })
  it('W03 lets the last column grow only as far as the text is wide', () => {
    const last = dragging.step({ kind: 'column', table: 'k_1', page: 0, column: 2, widths: [100, 60, 80], room: 300, from: 340, by: 0 }, { kind: 'to', x: 900, y: 0 })
    expect(last.kind === 'column' ? widthsAfter(last) : []).toEqual([100, 60, 140])
  })
  it('W08 keeps the proportions of a picture at a corner and holds the corner across from it', () => {
    const drag = dragging.step({ kind: 'size', picture: 'k_1/d3', page: 0, grip: { across: -1, down: -1 }, was: box, from: { x: 100, y: 100 }, now: box }, { kind: 'to', x: 0, y: 90 })
    expect(drag.kind === 'size' ? drag.now : undefined).toEqual({ x: 0, y: 50, width: 300, height: 150 })
  })
})
