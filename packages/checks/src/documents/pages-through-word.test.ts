import { readFile } from 'node:fs/promises'
import { convertDocument, doc, documents, recipientCopies, writeDocument, type DocReader } from '@office/doc'
import { loadFonts } from '@office/draw'
import { everyElement, OfficePackage, textOf, textOfBytes, unpackFiles } from '@office/ooxml'
import { isRefusal, type RawEdit, type Refusal, type SessionHost } from '@office/core'
import { expect, it } from 'vitest'
import { readRtf, rtfText } from '../engines/rtf-reader.ts'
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
const host: SessionHost = { context: () => contextFrom('h') }
const note = 'Page numbers show ? until Word updates the fields, because this copy was made without a page layout'
function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('W06 says in its notes that a copy made without a page layout has unknown pages [cap:DO-48] [cap:CMD-DOCUMENT-ADD-REFERENCE]', () => {
  const plain = good(documents.open(made().save(), host).exportOffice()),
    listed = good(documents.open(made(contents).save(), host).exportOffice()),
    referring = good(documents.open(made(reference).save(), host).exportOffice())
  expect(plain).not.toHaveProperty('notes')
  expect(listed).not.toHaveProperty('notes')
  expect(referring).toHaveProperty('notes', [note])
})
it('W06 lays out the pages of recipient copies when it has fonts, and says so when it has none [cap:DO-48] [cap:DO-55]', async () => {
  const template = made(
      { edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'Dear {{name}}' }] },
      { ...reference, at: 'paragraph 2' },
      { edit: 'insertBreak', where: { before: 'Results' }, kind: 'page' },
    ).save(),
    rows = [{ values: { name: 'Ada' } }],
    fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url)))
  const words = (all: ReturnType<typeof recipientCopies>): unknown =>
    good(all).map((one) =>
      'file' in one
        ? [
            OfficePackage.open(one.file)
              .text('word/document.xml')
              ?.match(/>See .*?<w:t[^>]*>([?\d])</)?.[1],
            one.notes,
          ]
        : one,
    )
  expect(words(recipientCopies(template, rows, contextFrom('m'), fonts))).toEqual([['2', undefined]])
  expect(words(recipientCopies(template, rows, contextFrom('m')))).toEqual([['?', [note]]])
})
const isUnknown = (text: string): boolean => text.startsWith('Page numbers show ?')
function convertedText(format: 'odt' | 'rtf' | 'html', bytes: Uint8Array): string {
  if (format === 'rtf') return rtfText(readRtf(bytes))
  const text =
    format === 'odt' ? textOfBytes(unpackFiles(bytes).get('content.xml') ?? new Uint8Array()) : textOfBytes(bytes)
  return text.replace(/<[^>]*>/g, '')
}
it.each(['odt', 'rtf', 'html'] as const)(
  'W06 writes the page of a reference into a converted copy, and says so when the pages are unknown: %s [cap:DO-48] [cap:DO-71]',
  (format) => {
    const file = made(reference).reader,
      known = good(convertDocument(file, format, { copy: 'full', pageOf: () => '3' })),
      unknown = good(convertDocument(file, format))
    expect(convertedText(format, known.bytes)).toContain('See 3')
    expect(known.notes.filter(isUnknown)).toEqual([])
    expect(convertedText(format, unknown.bytes)).toContain('See ?')
    expect(unknown.notes.filter(isUnknown)).toHaveLength(1)
  },
)
it('W06 says in the notes of a DOC copy that its pages are unknown [cap:DO-48] [cap:DO-71]', () => {
  const file = made(reference).reader
  expect(good(convertDocument(file, 'doc', { copy: 'full', pageOf: () => '3' })).notes.filter(isUnknown)).toEqual([])
  expect(good(convertDocument(file, 'doc')).notes.filter(isUnknown)).toHaveLength(1)
})
