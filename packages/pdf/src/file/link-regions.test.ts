import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, pdf, type PdfReader, type PdfDraft } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'
function accept<T>(item: T | Refusal) {
  if (isRefusal(item)) throw Error(item.message)
  return item
}
const region = { left: 20, bottom: 30, right: 50, top: 60 }
const named = { kind: 'named', name: 'Summary', page: 2 } as const
const example = { revision: 0, page: 1, region, destination: named }
const web = { kind: 'web', url: 'https://example.org/a(b)?quarter=1' } as const
type Input = Omit<typeof example, 'destination'> & {
  readonly id?: string
  readonly destination:
    | { readonly kind: 'page'; readonly page: number }
    | { readonly kind: 'named'; readonly name: string; readonly page?: number }
    | { readonly kind: 'web'; readonly url: string }
}
type View = { readonly pdfLinks: () => readonly (Omit<Input, 'revision'> & { readonly id: string })[] }
type Writer = View & { readonly setPdfLink: (request: Input) => number | Refusal }
function draft(bytes: Uint8Array): PdfDraft & Writer {
  const reader = accept(openPdf(bytes))
  const writer: PdfDraft & Writer = accept(reader.edit('editor', shelfContext()))
  expect(writer).toHaveProperty('setPdfLink')
  return writer
}
function reopened(bytes: Uint8Array): PdfReader & View {
  return accept(openPdf(bytes))
}
it('L09 creates a named PDF destination, reuses and moves it across pages, and reverses creation without duplicates [cap:PD-06] [cap:CMD-PDF-SET-PDF-LINK]', () => {
  const original = pageBytes(2, false, false, false)
  const writer = draft(original)
  expect(pdf.edits.map((op) => op.name)).toContain('setPdfLink')
  expect(writer.setPdfLink(example)).toBe(1)
  expect(writer.setPdfLink(example)).toBe(1)
  const linked = { ...example, revision: 1, page: 2, destination: { kind: 'named', name: 'Summary' } } as const
  expect(writer.setPdfLink(linked)).toBe(2)
  const [first, second] = writer.pdfLinks()
  if (first === undefined || second === undefined) throw Error('Missing linked regions')
  expect(first.destination).toEqual(named)
  expect(second.destination).toEqual(named)
  expect(writer.setPdfLink({ ...example, id: first.id, revision: 2, destination: { ...named, page: 1 } })).toBe(3)
  const output = accept(writer.save())
  expect(Buffer.from(output).toString('latin1')).toContain('/Summary [3 0 R /Fit]')
  expect(
    reopened(output)
      .pdfLinks()
      .map((item) => item.destination),
  ).toEqual([
    { ...named, page: 1 },
    { ...named, page: 1 },
  ])
  expect(writer.undo()).toBe(4)
  expect(writer.pdfLinks().map((item) => item.destination)).toEqual([named, named])
  expect(writer.undo()).toBe(5)
  expect(writer.undo()).toBe(6)
  expect(accept(writer.save())).toEqual(original)
  expect(writer.redo()).toBe(7)
  expect(reopened(accept(writer.save())).pdfLinks()).toEqual([first])
})
it('L09 rewrites an imported PDF annotation as a passive web region and then a page while preserving its identity [cap:PD-06] [cap:CMD-PDF-SET-PDF-LINK]', () => {
  const original = pageBytes(1, false, true, true)
  const writer = draft(original)
  const command = { ...example, id: 'l_8g0R', destination: web }
  expect(writer.setPdfLink(command)).toBe(1)
  const saved = accept(writer.save())
  expect(Buffer.from(saved).toString('latin1')).toContain('/S /URI')
  const view = reopened(saved)
  expect(view.pdfLinks()).toEqual([{ id: 'l_8g0R', page: 1, region, destination: web }])
  expect(view.links()).toEqual([])
  expect(view.bookmarks()).toEqual(accept(openPdf(original)).bookmarks())
  const copy = draft(saved)
  expect(copy.setPdfLink({ ...command, revision: 0, destination: { kind: 'page', page: 1 } })).toBe(1)
  const changed = accept(copy.save())
  expect(Buffer.from(changed).toString('latin1')).not.toContain('example.org')
  expect(reopened(changed).links()).toEqual([{ id: 'l_8g0R', page: 1, rect: [20, 30, 50, 60], target: 1 }])
})
it('L09 refuses bad PDF actions, missing names, credentials and hidden regions without history [cap:PD-06] [cap:CMD-PDF-SET-PDF-LINK]', () => {
  const original = pageBytes(1, false, false, false)
  const writer = draft(original)
  for (const url of [
    'javascript:void(0)',
    'file:///etc/hosts',
    'https://user:pass@example.org',
    'https://example.org/\n',
    'https://example.org/\\bad',
    'http://',
  ]) {
    expect(writer.setPdfLink({ ...example, destination: { kind: 'web', url } })).toHaveProperty('refused', 'invalid')
  }
  expect(writer.setPdfLink({ ...example, region: { ...region, left: 1 } })).toHaveProperty('refused', 'invalid')
  expect(writer.setPdfLink({ ...example, destination: { kind: 'named', name: 'Missing' } })).toHaveProperty(
    'refused',
    'invalid',
  )
  expect(writer.setPdfLink({ ...example, id: 'l_80g0R' })).toHaveProperty('refused', 'deleted')
  expect(writer.setPdfLink({ ...example, revision: 5 })).toHaveProperty('refused', 'changed_since')
  expect(writer.history().revision).toBe(0)
  expect(accept(writer.save())).toEqual(original)
})
