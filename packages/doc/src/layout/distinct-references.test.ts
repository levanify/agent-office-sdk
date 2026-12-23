import { LocalSession } from '@office/core'
import { everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents } from '../public.ts'
import { done, host, main } from './section-widths.cases.ts'

it('W09 keeps the text and native marks of two targets distinct across independent edits and DOCX reopen [cap:DO-48]', () => {
  const file = documents.create('Independent targets', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['First ', 'Second ', 'North', 'South'].map((paragraph) => ({ paragraph })),
      },
    ]),
  )
  const session = new LocalSession(doc, done(file.save()), host)
  const reference = (at: string, to: string) => ({ edit: 'addReference', at, to, show: 'text' })
  done(session.applyBatch([reference('paragraph 1', 'paragraph 3')]))
  done(session.applyBatch([reference('paragraph 2', 'paragraph 4')]))
  const current = () => done(documents.open(done(session.save()), host))
  const texts = () => done(current().read()).text?.map((entry) => entry.text)
  const both = ['First North', 'Second South', 'North', 'South']
  expect(texts()).toEqual(both)
  done(session.undo())
  expect(texts()).toEqual(['First North', 'Second ', 'North', 'South'])
  done(session.redo())
  expect(texts()).toEqual(both)
  const bytes = done(current().exportOffice()).bytes
  const root = OfficePackage.open(bytes).xml(main)
  if (!root) throw Error('No document')
  const marks = [...everyElement(root)].filter((e) => e.name === 'w:bookmarkStart')
  expect(marks).toHaveLength(2)
  expect(new Set(marks.map((m) => m.attributes['w:name'])).size).toBe(2)
  expect(new Set(marks.map((m) => m.attributes['w:id'])).size).toBe(2)
  expect(
    done(done(documents.importOffice(bytes, 'Targets.docx', host)).read()).text?.map((entry) => entry.text),
  ).toEqual(both)
})
