import { isRefusal, LocalSession } from '@office/core'
import type { Instruction } from '@office/draw'
import { at, checkPackage, childrenOf, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents, documentPages, openSnapshot } from '../public.ts'
import { done, fonts, host, main } from './section-widths.cases.ts'

const expression = '\\frac{x_{i}^{2}}{\\sqrt{\\sqrt[3]{y}}}'
const equation = { edit: 'equation', at: 'paragraph 1', offset: 5, expression }
function sample() {
  const file = documents.create('Model', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Cost = 5' }, { paragraph: '' }] }]))
  return new LocalSession(doc, done(file.save()), host)
}
function inspect(session: ReturnType<typeof sample>) {
  const file = done(documents.open(done(session.save()), host))
  const reply = done(file.read({ what: 'object', place: 'paragraph 1' }))
  return reply.objects?.[0]
}
function baseline(list: readonly Instruction[], text: string, top = 0): number {
  for (const one of list) {
    if (one.kind === 'glyphs' && one.text === text) return top + (one.glyphs[0]?.y ?? 0)
    if ('inside' in one) {
      const value = baseline(one.inside, text, top + (one.kind === 'group' ? one.matrix[5] : 0))
      if (Number.isFinite(value)) return value
    }
  }
  return Number.NaN
}
it('W04 edits a nested Word fraction and returns indexed radicals, scripts and stacked ink after DOCX import [cap:CMD-DOCUMENT-EQUATION] [cap:DO-43]', () => {
  const session = sample()
  expect(isRefusal(session.applyBatch([equation]))).toBe(false)
  const original = { equations: [{ index: 1, offset: 5, expression, mathStyle: 'inline' }] }
  expect(inspect(session)).toMatchObject(original)
  const file = done(documents.open(done(session.save()), host))
  const pack = OfficePackage.open(done(file.exportOffice()).bytes),
    root = pack.xml(main)
  if (!root) throw Error('Missing document')
  expect(checkPackage(pack)).toEqual([])
  const paragraph = childrenOf(at(root, 'w:body'), 'w:p')[0]
  const fraction = at(paragraph, 'm:oMath', 'm:f')
  expect([...everyElement(root)].filter((e) => e.name === 'm:rad')).toHaveLength(2)
  const power = at(fraction, 'm:num', 'm:sSubSup')
  expect(textOf(at(power, 'm:e', 'm:r', 'm:t'))).toBe('x')
  expect(textOf(at(power, 'm:sub', 'm:r', 'm:t'))).toBe('i')
  expect(textOf(at(power, 'm:sup', 'm:r', 'm:t'))).toBe('2')
  const inner = at(fraction, 'm:den', 'm:rad', 'm:e', 'm:rad')
  expect(textOf(at(inner, 'm:deg', 'm:r', 'm:t'))).toBe('3')
  expect(textOf(at(inner, 'm:e', 'm:r', 'm:t'))).toBe('y')
  const back = done(documents.importOffice(pack.save(), 'Model.docx', host))
  const again = new LocalSession(doc, done(back.save()), host)
  expect(inspect(again)).toMatchObject(original)
  const page = documentPages(openSnapshot(done(back.save())), fonts).page(0)
  expect(page?.notExact.join(' ')).not.toContain('plain text')
  const positions = (name: string) => baseline(page?.instructions ?? [], name)
  expect(positions('2')).toBeLessThan(positions('x'))
  expect(positions('i')).toBeGreaterThan(positions('x'))
  expect(positions('i')).toBeLessThan(positions('y'))
  expect(positions('3')).toBeLessThan(positions('y'))
  const change = { edit: 'equation', at: 'paragraph 1', index: 1 }
  const next = '\\frac{t}{\\sqrt{z^{2}}}'
  done(again.applyBatch([{ ...change, expression: next }]))
  expect(inspect(again)).toMatchObject({ equations: [{ index: 1, offset: 5, expression: next }] })
  done(again.applyBatch([{ ...change, expression: null }]))
  expect(inspect(again)).not.toHaveProperty('equations')
  done(again.undo())
  expect(inspect(again)).toMatchObject({ equations: [{ expression: next }] })
  done(again.undo())
  expect(inspect(again)).toMatchObject(original)
  done(again.redo())
  expect(inspect(again)).toMatchObject({ equations: [{ expression: next }] })
})
