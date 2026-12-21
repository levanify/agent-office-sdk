import { child, childrenOf, everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'
import { box, done, fonts, host, main, unequal } from './section-widths.cases.ts'

it('W04 refuses to discard unequal column widths on a spacing-only request [cap:DO-20]', () => {
  const file = unequal(), before = done(file.save())
  expect(file.edit([{ edit: 'setSection', section: 'all', between: 30 }])).toHaveProperty('refused', 'invalid')
  expect(done(file.save())).toEqual(before)
})
it('W04 places a forced column break across a visible rule and retains explicit widths through reopen [cap:DO-20]', () => {
  const file = unequal(), other = documents.open(done(file.save()), host), base = file.revision
  done(file.editAt(base, [{ edit: 'setSection', section: 'all', line: true }]))
  expect(file.editAt(base, [{ edit: 'setSection', section: 'all', line: false }])).toHaveProperty('refused', 'changed_since')
  const rule = (doc: typeof file) => done(doc.pages(fonts)).page(0)?.instructions.some((i) => i.kind === 'path' && i.path.startsWith('M246 '))
  expect(rule(file)).toBe(true)
  expect(rule(other)).toBe(false)
  expect(box(file).x[0]).toBe(54)
  expect(box(file).x.at(-1)).toBe(258)
  done(file.undo())
  expect(rule(file)).toBe(false)
  done(file.redo())
  const bytes = done(file.exportOffice()).bytes, root = OfficePackage.open(bytes).xml(main)
  if (root === undefined) throw new Error('Missing document')
  const cols = child(child(child(root, 'w:body'), 'w:sectPr'), 'w:cols')
  expect(cols?.attributes).toMatchObject({ 'w:sep': '1', 'w:equalWidth': '0' })
  expect(childrenOf(cols, 'w:col').map((c) => c.attributes['w:w'])).toEqual(['3600', '6000'])
  expect([...everyElement(root)].find((e) => e.name === 'w:br')?.attributes['w:type']).toBe('column')
  const copy = done(documents.importOffice(bytes, 'Rule.docx', host))
  expect(box(copy)).toEqual(box(file))
  expect(rule(copy)).toBe(true)
  done(copy.edit([{ edit: 'setSection', section: 'all', columns: 2, between: 24 }]))
  expect(box(copy).columns).toEqual([[54, 240], [318, 240]])
})
