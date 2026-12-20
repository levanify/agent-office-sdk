import { expect, it } from 'vitest'
import { documentPages, documents, openSnapshot } from '../public.ts'
import { done, fonts, host, unequal } from './section-widths.cases.ts'

it('W04 wraps the same monospaced text in the narrow column only, including after DOCX reimport [cap:DO-20]', () => {
  const file = unequal(), text = 'Alpha beta gamma delta epsilon zeta.'
  const sample = (draft: typeof file) => {
    const reader = openSnapshot(done(draft.save())), pages = documentPages(reader, fonts)
    return reader.blocks.filter((b) => reader.inline(b.element).text === text).map((b) => pages.linesOn(0).filter((line) => line.block === b.id).length)
  }
  done(file.edit([
    { edit: 'setText', at: 'paragraph 1', text },
    { edit: 'setText', at: 'paragraph 3', text },
    { edit: 'setTextStyle', at: 'paragraph 1', style: { font: 'Liberation Mono', size: 12 } },
    { edit: 'setTextStyle', at: 'paragraph 3', style: { font: 'Liberation Mono', size: 12 } },
  ]))
  expect(sample(file)).toEqual([2, 1])
  const bytes = done(file.exportOffice()).bytes
  expect(sample(done(documents.importOffice(bytes, 'Measure.docx', host)))).toEqual([2, 1])
})
