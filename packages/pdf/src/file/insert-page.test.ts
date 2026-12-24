import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, pdf, type PdfDraft } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
const paper = { width: 612, height: 792 }
const edit = { after: '3 0 R', size: paper, rotation: 90, revision: 0 } as const
type Insert = {
  readonly after: string | null
  readonly size: typeof paper
  readonly rotation: 0 | 90 | 180 | 270
  readonly revision: number
}
interface Writer extends PdfDraft {
  readonly insertPage: (input: Insert) => number | Refusal
}

it('L09 inserts a blank rotated PDF page and preserves link and bookmark identities across prepend and undo [cap:PD-19] [cap:CMD-PDF-INSERT-PAGE]', () => {
  const bytes = pageBytes(1, false, true, true),
    reader = done(openPdf(bytes))
  const draft: Writer = done(reader.edit('owner', shelfContext()))
  expect(pdf.edits.map((item) => item.name).sort()).toEqual([
    'addPagePicture',
    'addPageText',
    'bates',
    'deletePages',
    'editPagePictures',
    'editPageText',
    'editText',
    'fill',
    'formField',
    'highlight',
    'imageCrop',
    'imageOrder',
    'imageRotation',
    'ink',
    'insertImage',
    'insertPage',
    'movePages',
    'pageBoxes',
    'pageFurniture',
    'removeAnnotation',
    'replacePageText',
    'replaceText',
    'replyAnnotation',
    'reviewAnnotation',
    'rotatePages',
    'setBookmarks',
    'setImageBounds',
    'setLayer',
    'setLinkTarget',
    'setPdfLink',
    'setTextBounds',
    'setTextBox',
    'setTextStyle',
    'stamp',
    'strike',
    'underline',
    'watermark',
  ])
  expect(draft.insertPage(edit)).toBe(1)
  expect(draft.insertPage(edit)).toBe(1)
  expect(draft.insertPage({ ...edit, rotation: 0 })).toHaveProperty('refused', 'changed_since')
  expect(draft.links()[0]).toMatchObject({ page: 1, target: 3 })
  const saved = done(draft.save()),
    copy = done(openPdf(saved))
  const raw = Buffer.from(saved).toString('latin1')
  expect(raw).toContain('/Kids [3 0 R 9 0 R 4 0 R]')
  expect(raw).toContain('/Count 3')
  expect(raw).toContain('/Dest [4 0 R /Fit]')
  expect(copy.count).toBe(3)
  expect(done(copy.render({ page: 2 }))).toMatchObject({
    id: '9 0 R',
    drawing: { width: 792, height: 612, notExact: [] },
  })
  expect(done(copy.render({ page: 1 }))).toEqual(done(reader.render({ page: 1 })))
  expect(done(copy.render({ page: 3 }))).toEqual({
    ...done(reader.render({ page: 2 })),
    drawing: { ...done(reader.render({ page: 2 })).drawing, title: 'Page 3', sourceNumber: 3 },
  })
  expect(copy.links()[0]).toMatchObject({ page: 1, target: 3 })
  expect(copy.bookmarks()).toEqual(reader.bookmarks())
  expect(draft.insertPage({ ...edit, after: null, revision: 1, rotation: 0 })).toBe(2)
  expect(draft.links()[0]).toMatchObject({ page: 2, target: 4 })
  expect(draft.bookmarks()[0]?.page).toBe(2)
  const prepended = done(openPdf(done(draft.save())))
  expect(prepended.links()[0]).toMatchObject({ page: 2, target: 4 })
  expect(done(prepended.bookmarks())[0]?.page).toBe(2)
  expect(done(prepended.navigate({ page: 3, zoom: 1 })).id).toBe('9 0 R')
  expect(draft.undo()).toBe(3)
  expect(draft.save()).toEqual(saved)
  expect(draft.undo()).toBe(4)
  expect(draft.save()).toEqual(bytes)
  expect(draft.redo()).toBe(5)
  expect(draft.save()).toEqual(saved)
})

it('L09 refuses invalid PDF page sizes and missing anchors without allocating a page or changing history [cap:PD-19] [cap:CMD-PDF-INSERT-PAGE]', () => {
  const bytes = pageBytes(1, false, true, true),
    doc = done(openPdf(bytes))
  expect(doc.edit('viewer', shelfContext())).toHaveProperty('refused', 'not_allowed')
  const draft: Writer = done(doc.edit('editor', shelfContext()))
  expect(draft).toHaveProperty('insertPage')
  expect(draft.insertPage({ ...edit, after: '42 0 R' })).toHaveProperty('refused', 'deleted')
  expect(draft.insertPage({ ...edit, after: '3 1 R' })).toHaveProperty('refused', 'invalid')
  for (const width of [0, -1, 42.2, 14401, Infinity])
    expect(draft.insertPage({ ...edit, size: { ...paper, width } })).toHaveProperty('refused', 'invalid')
  expect(draft.history()).toEqual({ revision: 0, undo: null, redo: null })
  expect(draft.save()).toEqual(bytes)
})
