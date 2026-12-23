import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, pdfCommands } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
const context = () => ({ ...shelfContext(), author: 'u_private', authorName: 'Núria (QA)' })
const read = (bytes: Uint8Array) => done(openPdf(bytes))
const raw = (bytes: Uint8Array) => Buffer.from(bytes).toString('latin1')
const original = pageBytes(2, false, false, true)
const stamp = {
  page: 1,
  revision: 0,
  template: 'DRAFT' as const,
  date: '2024-03-04',
  box: { x: 5, y: 4, width: 76, height: 24 },
}
const annotation = 'a_1'
const note = 'Check (x) \\ café 😄'
function marked() {
  const editor = done(read(original).edit('editor', context()))
  done(editor.stamp(stamp))
  return done(editor.save())
}
it('L09 reopens a native PDF annotation reply with context attribution and rejects dangling references [cap:PD-34] [cap:CMD-PDF-REPLY-ANNOTATION]', () => {
  expect(pdfCommands.find((e) => e.name === 'replyAnnotation')?.role).toBe('commenter')
  const file = read(marked())
  expect(file.comment('viewer', context())).toHaveProperty('refused', 'not_allowed')
  const draft = done(file.comment('commenter', context()))
  expect('reviewAnnotation' in draft).toBe(false)
  const input = { revision: 0, annotation, reply: note }
  for (const reply of [' ', 'x'.repeat(193), 'a\0b', '\ud800'])
    expect(draft.replyAnnotation({ ...input, reply })).toHaveProperty('refused', 'invalid')
  expect(draft.replyAnnotation({ ...input, annotation: 'a_8' })).toHaveProperty('refused', 'deleted')
  expect(draft.replyAnnotation(input)).toBe(1)
  expect(draft.replyAnnotation(input)).toBe(1)
  expect(draft.replyAnnotation({ ...input, reply: 'different' })).toHaveProperty('refused', 'changed_since')
  const bytes = done(draft.save())
  const text = raw(bytes)
  expect(text).toContain('/Subtype /Text')
  expect(text).toContain('/IRT 7 0 R')
  expect(text).toContain('/RT /R')
  expect(text).not.toContain('u_private')
  expect(openPdf(Buffer.from(text.replace('/IRT 7 0 R', '/IRT 6 0 R'), 'latin1'))).toHaveProperty('refused')
  const reopened = read(bytes)
  expect(reopened.reviews()).toMatchObject([
    {
      annotation,
      page: 1,
      state: 'open',
      entries: [{ reply: note, author: 'Núria (QA)', at: context().now, before: 'open', state: 'open' }],
    },
  ])
  expect(reopened.links()).toEqual(file.links())
  expect(reopened.annotations()).toEqual(file.annotations())
  expect(reopened.render({ page: 1, intent: 'print' })).toEqual(file.render({ page: 1, intent: 'print' }))
  expect(draft.undo()).toBe(2)
  expect(read(done(draft.save())).reviews()[0]?.entries).toEqual([])
  expect(draft.redo()).toBe(3)
  expect(read(done(draft.save())).reviews()).toEqual(reopened.reviews())
})
it('L09 restores a previous PDF review state as a transition and bounds history per annotation [cap:PD-34] [cap:CMD-PDF-REVIEW-ANNOTATION] [cap:CMD-PDF-REPLY-ANNOTATION]', () => {
  expect(pdfCommands.find((e) => e.name === 'reviewAnnotation')?.role).toBe('editor')
  const draft = done(read(original).edit('editor', context()))
  done(draft.stamp(stamp))
  const request = { revision: 1, annotation, state: 'accepted' as const, reply: 'OK' }
  expect(draft.reviewAnnotation({ ...request, state: 'open' })).toHaveProperty('refused', 'invalid')
  expect(draft.reviewAnnotation(request)).toBe(2)
  expect(draft.reviewAnnotation(request)).toBe(2)
  done(draft.replyAnnotation({ annotation, revision: 2, reply: 'Revisit' }))
  done(draft.reviewAnnotation({ annotation, revision: 3, state: 'rejected' }))
  done(draft.reviewAnnotation({ annotation, revision: 4, state: 'accepted' }))
  const bytes = done(draft.save())
  expect(raw(bytes)).toContain('/StateModel (Review)')
  const first = read(bytes).reviews()[0]
  expect(first?.entries.map((e) => [e.before, e.state])).toEqual([
    ['open', 'accepted'],
    ['accepted', 'accepted'],
    ['accepted', 'rejected'],
    ['rejected', 'accepted'],
  ])
  expect(new Set(first?.entries.map((e) => e.id)).size).toBe(4)
  expect(draft.undo()).toBe(6)
  expect(read(done(draft.save())).reviews()[0]?.state).toBe('rejected')
  expect(draft.redo()).toBe(7)
  expect(read(done(draft.save())).reviews()[0]).toEqual(first)
  const append = done(read(bytes).comment('commenter', context()))
  for (let revision = 0; revision < 60; revision++)
    done(append.replyAnnotation({ annotation, revision, reply: 'x'.repeat(192) }))
  expect(append.replyAnnotation({ annotation, revision: 60, reply: 'overflow' })).toHaveProperty(
    'refused',
    'unsupported',
  )
  const full = read(done(append.save())).reviews()[0]
  expect(full?.thread).toBe(first?.thread)
  expect(full?.entries).toHaveLength(64)
})
