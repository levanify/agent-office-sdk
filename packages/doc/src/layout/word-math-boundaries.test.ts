import { isRefusal, LocalSession } from '@office/core'
import { element, mapElements, OfficePackage, textOf, withChildren } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents, documentPages, openSnapshot, read, writeOffice } from '../public.ts'
import { done, fonts, host, main } from './section-widths.cases.ts'
const target = { edit: 'equation', at: 'paragraph 1' }
const expression = '\\frac{Private}{\\sqrt{θ_{i}}}'
function sample() {
  const file = documents.create('Math boundaries', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: '' }, { paragraph: 'Revenue 📈' }] }]))
  return new LocalSession(doc, done(file.save()), host)
}
const opened = (session: ReturnType<typeof sample>) => done(documents.open(done(session.save()), host))
const contents = (session: ReturnType<typeof sample>) => OfficePackage.open(done(opened(session).exportOffice()).bytes)

it('W04 keeps display math alone, refuses malformed formulas and rolls back a mixed batch [cap:CMD-DOCUMENT-EQUATION] [cap:DO-43]', () => {
  const session = sample()
  done(session.applyBatch([{ ...target, expression, mathStyle: 'display' }]))
  const first = contents(session)
  expect(first.text(main)).toContain('<m:oMathPara>')
  const changed = { ...target, index: 1, expression: 'α^{2}+β^{2}' }
  const before = done(session.save())
  for (const invalid of [
    { ...target, expression },
    { ...target, expression: null },
    { ...target, index: 2, expression: null },
    { ...changed, offset: 0 },
    { ...target, at: 'paragraph 2', offset: 9, expression },
    { ...target, at: 'paragraph 2', mathStyle: 'display', expression },
    ...[
      '\\int{x}',
      'x_{a}_{b}',
      'x^y',
      'x^{ }',
      '\\frac{a}',
      '\\sqrt[]{}',
      '\\frac{a}{b}}',
      '{x}',
      '\\sqrt{'.repeat(17) + 'y' + '}'.repeat(17),
      'x'.repeat(2001),
      '\u0000',
      '\uD800',
    ].map((bad) => ({ ...changed, expression: bad })),
  ]) {
    expect(session.applyBatch([changed, invalid])).toHaveProperty('refused', 'invalid')
    expect(done(session.save())).toEqual(before)
  }
  done(session.applyBatch([changed]))
  expect(contents(session).text(main)).toContain('<m:oMathPara>')
  const file = done(documents.importOffice(contents(session).save(), 'Display.docx', host))
  expect(done(file.read({ what: 'object', place: 'paragraph 1' })).objects?.[0]).toMatchObject({
    equations: [{ index: 1, offset: 0, mathStyle: 'display', expression: changed.expression }],
  })
  const history = read(openSnapshot(done(file.save())), {
    role: 'owner',
    what: 'object',
    place: 'paragraph 1',
    limit: 10,
    after: undefined,
    historyDisplay: '2026-12-19',
  })
  if (isRefusal(history)) throw Error(history.message)
  expect(history.objects?.[0]).not.toHaveProperty('equations')
})

it('W04 preserves unsupported imported math and excludes invisible operands from structured reads and clean copies [cap:DO-43]', () => {
  const session = sample()
  done(session.applyBatch([{ ...target, expression }]))
  for (const hidden of [true, false]) {
    const pack = contents(session),
      root = pack.xml(main)
    if (!root) throw Error('Missing Word document')
    pack.setXml(
      main,
      mapElements(root, (e) => {
        if (hidden && e.name === 'm:r' && textOf(e) === 'Private')
          return withChildren(e, [element('w:rPr', {}, [element('w:vanish')]), ...e.children])
        if (!hidden && e.name === 'm:f')
          return withChildren(e, [element('m:fPr', {}, [element('m:type', { 'm:val': 'skw' })]), ...e.children])
        return e
      }),
    )
    const back = done(documents.importOffice(pack.save(), 'Mixed math.docx', host))
    const snapshot = openSnapshot(done(back.save()))
    const page = documentPages(snapshot, fonts).page(0)
    expect(page?.notExact.join(' ')).toContain('plain text')
    for (const role of ['owner', 'viewer', 'commenter', 'editor'] as const) {
      const result = read(snapshot, { role, what: 'object', place: 'paragraph 1', limit: 10, after: undefined })
      if (!isRefusal(result)) {
        expect(result.objects?.[0]).not.toHaveProperty('equations')
        if (hidden) expect(JSON.stringify(result.objects)).not.toContain('Private')
      }
    }
    const again = new LocalSession(doc, done(back.save()), host)
    expect(again.applyBatch([{ ...target, index: 1, expression: 'x' }])).toHaveProperty('refused', 'invalid')
    done(again.applyBatch([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Appendix' }] }]))
    expect(contents(again).text(main)).toContain(hidden ? 'w:vanish' : 'skw')
    if (hidden) {
      const clean = OfficePackage.open(
        done(writeOffice(snapshot, { copy: 'clean', format: 'office', place: undefined })).bytes,
      )
      expect(clean.text(main)).not.toContain('Private')
    }
  }
})
