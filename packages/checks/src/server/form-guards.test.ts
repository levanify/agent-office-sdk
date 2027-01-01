import { shelfContext } from '@office/draw'
import { openPdf, pageManifest, pdfEngine } from '@office/pdf'
import { expect, it } from 'vitest'
import { formExample } from './form-example.cases.ts'
import { good } from './test-office.ts'

it('L09 bounds PDF form input, preserves the client manifest and rejects malformed repeated controls [cap:PD-36] [cap:CMD-PDF-FILL]', () => {
  const bytes = formExample()
  const doc = good(openPdf(bytes))
  expect(doc.edit('viewer', shelfContext())).toHaveProperty('refused', 'not_allowed')
  const saved = pageManifest(doc.count, true)
  expect(Buffer.from(saved).toString('latin1')).toBe('{"pages":2,"fields":true}')
  expect(pdfEngine.save(pdfEngine.open(saved))).toEqual(saved)
  const draft = good(doc.edit('editor', shelfContext()))
  const first = { fieldId: 'f_5g0R', value: 'André (A)', revision: 0 }
  expect(draft.fill({ ...first, value: 'a\nb' })).toHaveProperty('refused', 'unsupported')
  expect(draft.fill({ ...first, value: '字' })).toHaveProperty('refused', 'unsupported')
  expect(draft.save()).toEqual(new Uint8Array(bytes))
  expect(draft.fill(first)).toBe(1)
  const one = good(draft.save())
  expect(good(openPdf(one)).fields()[0]?.value).toBe(first.value)
  expect(draft.fill({ ...first, value: '', revision: 1 })).toBe(2)
  const two = good(draft.save())
  expect(good(openPdf(two)).fields()[0]?.value).toBe('')
  expect(
    Buffer.from(two)
      .toString('latin1')
      .match(/\/Subtype \/Form\b/g),
  ).toHaveLength(2)
  expect(draft.undo()).toBe(3)
  expect(draft.save()).toEqual(one)
  const changed = (before: string, after: string) => {
    expect(before.length).toBe(after.length)
    const original = bytes.toString('latin1')
    expect(original).toContain(before)
    return openPdf(Buffer.from(original.replace(before, after), 'latin1'))
  }
  expect(changed('/P 4 0 R', '/P 3 0 R')).toHaveProperty('refused', 'invalid')
  expect(changed('/Kids [6 0 R 7 0 R]', '/Kids [6 0 R 6 0 R]')).toHaveProperty('refused', 'invalid')
  expect(changed('/MaxLen 30', '/AA     30')).toHaveProperty('refused', 'unsupported')
  expect(changed('/Rect [50 100 320 128]', '/Rect [50 100 920 128]')).toHaveProperty('refused', 'unsupported')
})
