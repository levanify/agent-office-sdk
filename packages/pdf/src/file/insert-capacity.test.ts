import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
function tree(count: number) {
  const leaves = Array.from({ length: count }, (_, i) => String(i + 4) + ' 0 R')
  const bodies = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count ' + count + ' /MediaBox [0 0 100 200] /Rotate 90 >>',
    '<< /Type /Pages /Parent 2 0 R /Kids [' + leaves.join(' ') + '] /Count ' + count + ' /CropBox [10 10 90 180] >>',
    ...leaves.map(() => '<< /Type /Page /Parent 3 0 R >>'),
  ]
  let data = '%PDF-1.7\n',
    rows = '0000000000 65535 f \n'
  for (const [i, body] of bodies.entries()) {
    rows += String(data.length).padStart(10, '0') + ' 00000 n \n'
    data += String(i + 1) + ' 0 obj\n' + body + '\nendobj\n'
  }
  const size = bodies.length + 1
  return Buffer.from(
    data +
      'xref\n0 ' +
      size +
      '\n' +
      rows +
      'trailer\n<< /Size ' +
      size +
      ' /Root 1 0 R >>\nstartxref\n' +
      data.length +
      '\n%%EOF\n',
    'latin1',
  )
}
const change = { edit: 'insertPage', after: '4 0 R', rotation: 0, size: { width: 120, height: 60 } } as const

it('L09 refuses a new PDF page before a nested tree would exceed the reopen limit [cap:PD-19] [cap:CMD-PDF-INSERT-PAGE]', () => {
  const draft = done(done(openPdf(tree(9998))).edit('editor', shelfContext()))
  expect(draft.editAt(0, [change])).toHaveProperty('refused', 'unsupported')
  expect(draft.history()).toEqual({ revision: 0, undo: null, redo: null })
})

it('L09 retries a nested PDF page insertion batch once without inheriting rotation or crop [cap:PD-19] [cap:CMD-PDF-INSERT-PAGE]', () => {
  const draft = done(done(openPdf(tree(2))).edit('editor', shelfContext()))
  expect(draft.editAt(0, [change])).toBe(1)
  expect(draft.editAt(0, [change])).toBe(1)
  expect(draft.editAt(0, [{ ...change, after: null }])).toHaveProperty('refused', 'changed_since')
  const copy = done(openPdf(done(draft.save())))
  expect(copy.count).toBe(3)
  expect(done(copy.render({ page: 2 }))).toMatchObject({ id: '6 0 R', drawing: { width: 120, height: 60 } })
  expect(done(copy.render({ page: 3 }))).toMatchObject({ id: '5 0 R', drawing: { width: 170, height: 80 } })
})
