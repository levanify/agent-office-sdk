import { isRefusal, type Refusal } from '@office/core'
import { shelfContext, type Instruction } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, type Rendition } from '../public.ts'
import { layered } from './layer-visibility.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
function ink(page: Rendition | Refusal) {
  if (isRefusal(page)) return page
  const colours = (items: readonly Instruction[]): string[] => items.flatMap((item): string[] => 'inside' in item ? colours(item.inside) : item.kind === 'path' && item.fill?.kind === 'solid' ? [item.fill.colour] : [])
  return colours(page.drawing.instructions)
}
const blue = '#0000FF', red = '#FF0000', green = '#00FF00'
it('L09 shows the selected screen layer in previews and honors independent print visibility [cap:PD-07]', () => {
  const reader = done(openPdf(layered()))
  expect(ink(reader.render({ page: 1 }))).toEqual([blue, red])
  expect(ink(reader.thumbnail({ page: 1, size: 80 }))).toEqual([blue, red])
  expect(ink(reader.render({ page: 1, intent: 'print' }))).toEqual([blue, green])
  expect(reader.layers()).toEqual([
    { id: 'g_6g0R', name: 'Green', view: false, print: true, order: 1, locked: false },
    { id: 'g_5g0R', name: 'Red (A)', view: true, print: false, order: 2, locked: false },
  ])
  expect(reader.edit('viewer', shelfContext())).toHaveProperty('refused', 'not_allowed')
})
it('L09 edits hidden groups and saves their order and print choice across bookmark history [cap:PD-07]', () => {
  const bytes = layered(), reader = done(openPdf(bytes)), editing = reader.edit('editor', shelfContext())
  expect(editing).not.toHaveProperty('refused')
  const draft = done(editing), second = done(reader.edit('editor', shelfContext()))
  const [a, b] = reader.layers()
  if (a === undefined || b === undefined) throw new Error('Expected two groups')
  const show = { revision: 0, id: a.id, view: true, print: false, order: 2 }
  expect(draft.setLayer(show)).toBe(1)
  expect(draft.setLayer(show)).toBe(1)
  expect(draft.setLayer({ revision: 0, id: b.id, view: false })).toHaveProperty('refused', 'changed_since')
  expect(ink(done(openPdf(done(draft.save()))).render({ page: 1 }))).toEqual([blue, red, green])
  expect(draft.setBookmarks({ revision: 1, entries: [{ title: 'Plan', page: 1, depth: 0 }] })).toBe(2)
  expect(draft.setLayer({ revision: 2, id: b.id, view: false, print: true })).toBe(3)
  const saved = done(draft.save()), reopened = done(openPdf(saved))
  expect(reopened.layers()).toEqual([{ ...b, view: false, print: true, order: 1 }, { ...a, view: true, print: false, order: 2 }])
  expect(reopened.bookmarks()).toEqual([{ title: 'Plan', page: 1, depth: 0 }])
  expect(ink(reopened.render({ page: 1 }))).toEqual([blue, green])
  expect(ink(reopened.render({ page: 1, intent: 'print' }))).toEqual([blue, red])
  expect(ink(reopened.thumbnail({ page: 1, size: 80 }))).toEqual([blue, green])
  expect(reopened.render({ page: 1 })).toMatchObject({ id: '3 0 R', drawing: { width: 70, height: 110 } })
  expect(Buffer.from(saved).toString('latin1')).toContain('/Order [5 0 R 6 0 R]')
  expect(Buffer.from(saved).toString('latin1').split('stream\n')[1]).toBe(Buffer.from(bytes).toString('latin1').split('stream\n')[1])
  expect(draft.undo()).toBe(4)
  expect(draft.undo()).toBe(5)
  expect(draft.bookmarks()).toEqual([])
  expect(draft.undo()).toBe(6)
  expect(draft.save()).toEqual(bytes)
  expect(draft.setLayer({ revision: 6, id: a.id, order: 3 })).toHaveProperty('refused', 'invalid')
  expect(draft.redo()).toBe(7)
  expect(draft.redo()).toBe(8)
  expect(draft.redo()).toBe(9)
  expect(draft.save()).toEqual(saved)
  expect(second.save()).toEqual(bytes)
  expect(ink(reader.thumbnail({ page: 1, size: 80 }))).toEqual([blue, red])
})
it('L09 rejects inconsistent optional content and refuses changes to locked groups without rewriting bytes [cap:PD-07]', () => {
  for (const extra of ['/OFF [5 0 R]', '/Locked [9 0 R]', '/Locked [5 0 R 5 0 R]']) expect(openPdf(layered({ extra }))).toHaveProperty('refused', 'invalid')
  for (const order of ['/Order [[5 0 R] 6 0 R]', '/RBGroups [[5 0 R 6 0 R]]']) expect(openPdf(layered({ order }))).toHaveProperty('refused', 'unsupported')
  const bytes = layered({ extra: '/Locked [5 0 R]' }), reader = done(openPdf(bytes))
  const draft = done(reader.edit('editor', shelfContext())), layer = reader.layers()[1]
  if (layer === undefined) throw new Error('Missing red group')
  expect(draft.setLayer({ revision: 0, id: layer.id, view: false })).toHaveProperty('refused', 'not_allowed')
  expect(draft.setLayer({ revision: 0, id: layer.id })).toHaveProperty('refused', 'invalid')
  expect(draft.save()).toEqual(bytes)
  expect(done(openPdf(layered({ catalog: '/Lang (en)' }))).edit('editor', shelfContext())).toHaveProperty('refused', 'unsupported')
})
it('L09 keeps nested groups hidden while applying graphics state and rejects unbalanced layer marks [cap:PD-07]', () => {
  const body = '/OC /B BDC /OC /A BDC 1 0 0 rg 10 10 20 20 re f EMC EMC 40 10 20 20 re f'
  const reader = done(openPdf(layered({ body })))
  expect(ink(reader.render({ page: 1 }))).toEqual([red])
  expect(ink(reader.render({ page: 1, intent: 'print' }))).toEqual([red])
  for (const broken of ['EMC', '/OC /A BDC', '/OC /C BDC EMC']) expect(done(openPdf(layered({ body: broken }))).render({ page: 1 })).toHaveProperty('refused', 'invalid')
  const deep = '/OC /A BDC '.repeat(65) + 'EMC '.repeat(65)
  expect(done(openPdf(layered({ body: deep }))).render({ page: 1 })).toHaveProperty('refused', 'unsupported')
})
