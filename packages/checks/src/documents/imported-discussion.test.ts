import { doc, readDocument, writeDocument } from '@office/doc'
import { OfficePackage, bytesOfText, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { contextFrom, did, openedFrom } from './sample-document.ts'
import { startWith } from './two-authors.ts'

const quote = 'paragraph 1 "48.2"'
const open = (bytes: Uint8Array) => openedFrom(doc.save(readDocument(bytes, 'Imported').doc))
function annotated() {
  const file = openedFrom(
    startWith([{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'Gross 48.2 before tax' }] }]),
  )
  did(file, [{ edit: 'addComment', at: quote, text: 'Amount?' }], contextFrom('a'))
  return OfficePackage.open(writeDocument(file.reader).bytes)
}
it('M01 keeps an added reply attached to a pre-2013 Word comment after two exports [cap:DO-58]', () => {
  const pack = annotated()
  const text = (path: string) => textOfBytes(pack.bytes(path) ?? new Uint8Array())
  const main = 'word/document.xml',
    comments = 'word/comments.xml'
  pack.setRelations(
    main,
    pack.relations(main).filter((r) => !r.type.endsWith('/commentsExtended')),
  )
  pack.remove('word/commentsExtended.xml')
  pack.setBytes(
    comments,
    bytesOfText(text(comments).replaceAll(/ (?:w14:paraId|xmlns:w14|xmlns:w15|mc:Ignorable)="[^"]*"/g, '')),
  )
  expect(text(comments)).not.toContain('paraId')
  const file = open(pack.save())
  const [root] = file.reader.margin.comments
  if (root === undefined) throw new Error('Missing root comment')
  expect(file.reader.addressOf(root.at)).toBe(quote)
  did(
    file,
    [
      { edit: 'replyToComment', comment: root.id, text: 'Yes.' },
      { edit: 'resolveComment', comment: root.id },
    ],
    contextFrom('b'),
  )
  const once = open(writeDocument(file.reader).bytes),
    twice = open(writeDocument(once.reader).bytes)
  for (const saved of [once, twice]) {
    expect(
      saved.reader.margin.comments.map((c) => [
        c.text,
        c.open,
        saved.reader.addressOf(c.at),
        c.replies.map((r) => r.text),
      ]),
    ).toEqual([['Amount?', false, quote, ['Yes.']]])
  }
})
it('M01 shows a deleted cited range in an imported document through a native save without exporting unrelated anchors [cap:DO-58]', () => {
  const file = open(annotated().save())
  const places = () => file.reader.margin.comments.map((c) => file.reader.addressOf(c.at))
  expect(places()).toEqual([quote])
  did(file, [{ edit: 'setText', at: 'paragraph 1', part: { from: 6, to: 10 }, text: '' }], contextFrom('c'))
  expect(places()).toEqual([undefined])
  const again = openedFrom(file.save())
  expect(again.reader.margin.comments.map((c) => [c.text, again.reader.addressOf(c.at)])).toEqual([
    ['Amount?', undefined],
  ])
  expect(open(writeDocument(again.reader).bytes).reader.margin.comments).toHaveLength(0)
})
