import { LocalSession } from '@office/core'
import { OfficePackage, everyElement } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents } from '../public.ts'
import { done, host, main } from './section-widths.cases.ts'

it('W01 W04 keeps a discretionary hyphen as a Word marker through export, editing, undo and reopening [cap:DO-26]', () => {
  const file = documents.create('Soft breaks', host)
  const text = 'alpha\u00adbeta, alpha-beta'
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: text }] }]))
  const bytes = done(file.exportOffice()).bytes
  const tree = OfficePackage.open(bytes).xml(main)
  if (!tree) throw Error('Missing Word body')
  expect([...everyElement(tree)].filter((e) => e.name === 'w:softHyphen')).toHaveLength(1)
  const copy = done(documents.importOffice(bytes, 'Breaks.docx', host))
  const at = 'paragraph 1'
  expect(done(copy.read({ what: 'content', place: at })).text?.[0]?.text).toBe(text)
  const session = new LocalSession(doc, done(copy.save()), host)
  const para = () => {
    const reader = session.reader
    if (!reader) throw Error('No open document')
    const p = reader.body.blocks[0]
    if (!p) throw Error('No first paragraph')
    return reader.inline(p).text
  }
  done(session.applyBatch([{ edit: 'setText', at, part: { find: 'beta,' }, text: 'gamma,' }]))
  expect(para()).toBe('alpha\u00adgamma, alpha-beta')
  done(session.undo())
  expect(para()).toBe(text)
  done(session.redo())
  expect(para()).toBe('alpha\u00adgamma, alpha-beta')
})
