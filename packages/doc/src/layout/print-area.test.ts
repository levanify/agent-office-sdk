import { child, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'
import { box, done, host, main, unequal } from './section-widths.cases.ts'

it('W05 refuses a paper size that pushes an imported fixed column outside the print area by one twip [cap:DO-17]', () => {
  const file = unequal(), base = file.revision, before = done(file.save())
  expect(file.edit([{ edit: 'setText', at: 'paragraph 1', text: 'Changed' }, { edit: 'setSection', section: 'all', paper: { width: 611.95, height: 792 } }])).toHaveProperty('refused', 'invalid')
  expect(file.revision).toBe(base)
  expect(done(file.save())).toEqual(before)
})
it('W05 changes paper orientation and returns to the exact fixed print width through DOCX reopen [cap:DO-17]', () => {
  const file = unequal(), other = documents.open(done(file.save()), host), base = file.revision, original = box(file)
  expect(original.size).toEqual({ width: 612, height: 792 })
  expect(original.columns).toEqual([[54, 180], [258, 300]])
  done(file.editAt(base, [{ edit: 'setSection', section: 'all', paper: 'Letter', direction: 'landscape' }]))
  expect(file.editAt(base, [{ edit: 'setSection', section: 'all', direction: 'portrait' }])).toHaveProperty('refused', 'changed_since')
  expect(box(file).size).toEqual({ width: 792, height: 612 })
  expect(box(other)).toEqual(original)
  done(file.undo())
  expect(box(file)).toEqual(original)
  done(file.redo())
  const bytes = done(file.exportOffice()).bytes, section = child(child(OfficePackage.open(bytes).xml(main), 'w:body'), 'w:sectPr')
  expect(child(section, 'w:pgSz')?.attributes).toMatchObject({ 'w:w': '15840', 'w:h': '12240', 'w:orient': 'landscape' })
  expect(child(section, 'w:pgMar')?.attributes).toMatchObject({ 'w:left': '1080', 'w:right': '1080' })
  const copy = done(documents.importOffice(bytes, 'Wide.docx', host))
  expect(box(copy)).toEqual(box(file))
  done(copy.edit([{ edit: 'setSection', section: 'all', direction: 'portrait' }]))
  expect(box(copy)).toEqual(original)
})
