import { doc, writeDocument, type DocReader } from '@office/doc'
import { everyElement, OfficePackage, textOf } from '@office/ooxml'
import type { RawEdit } from '@office/core'
import { expect, it } from 'vitest'
import { contextFrom, did, openedFrom } from './sample-document.ts'

const opening: RawEdit = {
  edit: 'insertBlocks',
  where: 'end',
  blocks: [{ paragraph: 'See ' }, { paragraph: 'Results', named: 'Heading 1' }, { paragraph: 'Text' }],
}
const contents: RawEdit = { edit: 'insertContents', where: 'start', to: 2 }
const reference: RawEdit = { edit: 'addReference', at: 'paragraph 1', to: 'Results', show: 'page' }
function made(...edits: readonly RawEdit[]) {
  const file = openedFrom(doc.empty('Pages')),
    context = contextFrom('s')
  for (const edit of [opening, ...edits]) did(file, [edit], context)
  return file
}
function written(reader: DocReader, page?: string) {
  const { bytes } = writeDocument(reader, { copy: 'full', ...(page === undefined ? {} : { pageOf: () => page }) }),
    root = OfficePackage.open(bytes).xml('word/document.xml')
  if (root === undefined) throw Error('Missing Word document')
  const nodes = [...everyElement(root)]
  return {
    asks: nodes.filter((one) => one.attributes['w:dirty'] === 'true').length,
    words: nodes
      .filter((one) => one.name === 'w:t')
      .map(textOf)
      .join('|'),
  }
}

it('W06 hands Word the page of a reference as it is, because Word refreshes too early and shows page 1 [cap:DO-48] [cap:CMD-DOCUMENT-ADD-REFERENCE]', () => {
  const file = made(reference)
  expect(written(file.reader, '3')).toEqual({ asks: 0, words: 'See |3|Results|Text' })
  expect(written(file.reader)).toEqual({ asks: 0, words: 'See |?|Results|Text' })
})
it('W06 lets a contents list ask Word for its pages only when no other page number stands in the text [cap:DO-15] [cap:CMD-DOCUMENT-INSERT-CONTENTS]', () => {
  const alone = made(contents)
  expect(written(alone.reader, '3').asks).toBeGreaterThan(0)
  const both = made(reference, contents)
  expect(written(both.reader, '3')).toEqual({ asks: 0, words: 'Contents|Results|3|See |3|Results|Text' })
})
