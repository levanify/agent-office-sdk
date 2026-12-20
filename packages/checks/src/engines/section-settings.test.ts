import { isRefusal } from '@office/core'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { childrenOf, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'

it('W05 keeps document-wide margins atomic through SDK history and DOCX export [cap:CMD-DOCUMENT-SET-SECTION]', () => {
  const file = documents.create('Facing pages', { context: shelfContext })
  function mirrors() {
    const saved = file.exportOffice()
    if (isRefusal(saved)) throw new Error(saved.message)
    return childrenOf(OfficePackage.open(saved.bytes).xml('word/settings.xml'), 'w:mirrorMargins')
  }
  const original = mirrors(), revision = file.revision
  expect(file.edit([{ edit: 'setSection', section: 'all', mirror: true }])).not.toHaveProperty('refused')
  expect(file.revision).toBe(revision + 1)
  expect(mirrors()).toHaveLength(1)
  expect(file.edit([{ edit: 'setSection', section: 'all', mirror: false }, { edit: 'setSection', section: 'section 1', mirror: true }])).toHaveProperty('refused')
  expect(file.revision).toBe(revision + 1)
  expect(mirrors()).toHaveLength(1)
  expect(file.undo()).not.toHaveProperty('refused')
  expect(mirrors()).toEqual(original)
  expect(file.redo()).not.toHaveProperty('refused')
  expect(mirrors()).toHaveLength(1)
  file.dispose()
})
