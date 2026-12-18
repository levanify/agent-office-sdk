import { deflateSync } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { pagesOfPdf } from './pdf-pages.ts'

const bytesOf = (...parts: readonly (string | Uint8Array)[]): Uint8Array => Buffer.concat(parts.map((p) => (typeof p === 'string' ? Buffer.from(p, 'latin1') : p)))
const packed = (objects: readonly (readonly [number, string])[]): Uint8Array => {
  const texts = objects.map(([, text]) => `${text} `), head = objects.map(([id], i) => `${id} ${texts.slice(0, i).join('').length}`).join(' ') + ' ', data = deflateSync(Buffer.from(head + texts.join(''), 'latin1'))
  return bytesOf(`9 0 obj\n<< /Type /ObjStm /N ${objects.length} /First ${head.length} /Filter /FlateDecode /Length ${data.length} >>\nstream\n`, data, '\nendstream\nendobj\n')
}
const plain = '%PDF-1.4\n1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n2 0 obj << /Type /Pages /Kids [3 0 R 4 0 R] /Count 7 >> endobj\n3 0 obj << /Type /Pages /Parent 2 0 R /Count 5 >> endobj\ntrailer << /Root 1 0 R >>\n%%EOF\n'
describe('the pages of a PDF', () => {
  it('L09 counts the pages of the whole document, not of one part', () => { expect(pagesOfPdf(bytesOf(plain))).toBe(7) })
  it('L09 takes the last version of a PDF that was changed afterwards', () => { expect(pagesOfPdf(bytesOf(plain, '2 0 obj << /Type /Pages /Kids [3 0 R] /Count 5 >> endobj\ntrailer << /Root 1 0 R /Prev 9 >>\n%%EOF'))).toBe(5) })
  it('L09 reads objects that are packed together', () => { expect(pagesOfPdf(bytesOf('%PDF-1.7\n', packed([[1, '<< /Type /Catalog /Pages 2 0 R >>'], [2, '<< /Type /Pages /Kids [3 0 R] /Count 8 0 R >>'], [8, '412']]), '10 0 obj << /Type /XRef /Root 1 0 R /Length 0 >>\nstream\n\nendstream\nendobj\n%%EOF'))).toBe(412) })
  it.each([['nothing', ''], ['no tree', '%PDF-1.4 trailer << /Root 1 0 R >>'], ['a cut-off file', plain.slice(0, 90)], ['a damaged part', '%PDF-1.7 9 0 obj << /Type /ObjStm /N 2 /First 8 /Filter /FlateDecode /Length 4 >>\nstream\nabcd\nendstream endobj trailer << /Root 1 0 R >>']])('L09 says that it cannot count %s', (_name, text) => { expect(isRefusal(pagesOfPdf(bytesOf(text)))).toBe(true) })
  it.each([['digits without an end', '1'.repeat(400_000)], ['objects that never end', '1 0 obj stream\nendstream\n'.repeat(60_000)], ['billions of packed objects', bytesOf('', packed([[1, 'x']])).toString().replace('/N 1 ', '/N 9999999999 ')]])('V11 does not count for long in a PDF with %s', (_name, text) => {
    const from = performance.now()
    expect(isRefusal(pagesOfPdf(bytesOf('%PDF-1.7\n', text)))).toBe(true)
    expect(performance.now() - from).toBeLessThan(5_000)
  })
})
