import { doc, readDocument, writeDocument } from '@office/doc'
import { OfficePackage, bytesOfText, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { contextFrom, did, openedFrom } from './sample-document.ts'
import { startWith } from './two-authors.ts'

const main = 'word/document.xml',
  office = 'http://schemas.microsoft.com/office',
  open = (bytes: Uint8Array) => openedFrom(doc.save(readDocument(bytes, 'Imported').doc)),
  textOf = (pack: OfficePackage, path: string) => textOfBytes(pack.bytes(path) ?? new Uint8Array())
function likedInWord(): OfficePackage {
  const file = openedFrom(
    startWith([{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'Gross 48.2 before tax' }] }]),
  )
  did(file, [{ edit: 'addComment', at: 'paragraph 1 "48.2"', text: 'Amount?' }], contextFrom('a'))
  did(file, [{ edit: 'addComment', at: 'paragraph 1 "Gross"', text: 'Net?' }], contextFrom('a'))
  const pack = OfficePackage.open(writeDocument(file.reader).bytes),
    numbers = [...textOf(pack, 'word/commentsExtended.xml').matchAll(/w15:paraId="(\w+)"/g)].map((m) => m[1] ?? ''),
    details = [
      [
        'commentsIds',
        '2016/09',
        `<w16cid:commentsIds xmlns:w16cid="${office}/word/2016/wordml/cid">${numbers.map((number, i) => `<w16cid:commentId w16cid:paraId="${number}" w16cid:durableId="2450BF2${i}"/>`).join('')}</w16cid:commentsIds>`,
      ],
      [
        'commentsExtensible',
        '2018/08',
        `<w16cex:commentsExtensible xmlns:w16cex="${office}/word/2018/wordml/cex" xmlns:w16="${office}/word/2018/wordml" xmlns:cr="${office}/comments/2020/reactions">${numbers.map((_, i) => `<w16cex:commentExtensible w16cex:durableId="2450BF2${i}" w16cex:dateUtc="2026-05-20T02:5${i}:00Z"><w16cex:extLst><w16:ext w16:uri="{CE6994B0-6A32-4C9F-8C6B-6E91EDA988CE}"><cr:reactions><cr:reaction reactionType="1"><cr:reactionInfo dateUtc="2026-05-21T02:5${i}:00Z"><cr:user userId="reader${i}" userProvider="None" userName="Reader ${i}"/></cr:reactionInfo></cr:reaction></cr:reactions></w16:ext></w16cex:extLst></w16cex:commentExtensible>`).join('')}</w16cex:commentsExtensible>`,
      ],
    ] as const
  for (const [kind, , xml] of details)
    pack.setBytes(
      `word/${kind}.xml`,
      bytesOfText(xml),
      `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`,
    )
  pack.setRelations(main, [
    ...pack.relations(main),
    ...details.map(([kind, year]) => ({
      id: `rId${kind}`,
      type: `${office}/${year}/relationships/${kind}`,
      target: `word/${kind}.xml`,
      external: false,
    })),
  ])
  return pack
}
const details = (bytes: Uint8Array) => {
  const pack = OfficePackage.open(bytes),
    linked = pack.relations(main).map((relation) => relation.target)
  return {
    linked: ['commentsIds', 'commentsExtensible'].filter((kind) => linked.some((path) => path.endsWith(`${kind}.xml`))),
    durable: [...textOf(pack, 'word/commentsIds.xml').matchAll(/durableId="(\w+)"/g)].map((m) => m[1]),
    likes: [
      ...textOf(pack, 'word/commentsExtensible.xml').matchAll(
        /durableId="(\w+)" [\w:]*dateUtc="([^"]*)"[\s\S]*?userName="([^"]*)"/g,
      ),
    ].map((m) => m.slice(1)),
  }
}
const first = ['2450BF20', '2026-05-20T02:50:00Z', 'Reader 0'],
  second = ['2450BF21', '2026-05-20T02:51:00Z', 'Reader 1'],
  linked = ['commentsIds', 'commentsExtensible']

it('M01 keeps who liked a Word comment and when it was written after a reply, a resolve and a new comment [cap:DO-58]', () => {
  const file = open(likedInWord().save()),
    [root] = file.reader.margin.comments
  if (root === undefined) throw new Error('Missing comment')
  did(
    file,
    [
      { edit: 'replyToComment', comment: root.id, text: 'Yes' },
      { edit: 'resolveComment', comment: root.id },
      { edit: 'addComment', at: 'paragraph 1 "before"', text: 'After?' },
    ],
    contextFrom('b'),
  )
  const once = writeDocument(file.reader).bytes,
    whole = { linked, durable: ['2450BF20', '2450BF21'], likes: [first, second] }
  expect(details(once)).toEqual(whole)
  expect(details(writeDocument(open(once).reader).bytes)).toEqual(whole)
})
it('M01 drops the likes of a deleted Word comment and keeps those of the other one [cap:DO-58]', () => {
  const file = open(likedInWord().save()),
    gone = file.reader.margin.comments.find((comment) => comment.text === 'Amount?')
  if (gone === undefined) throw new Error('Missing comment')
  did(file, [{ edit: 'deleteComment', comment: gone.id }], contextFrom('a'))
  const left = details(writeDocument(file.reader).bytes)
  expect(left.linked).toEqual(linked)
  expect(left.durable).toHaveLength(1)
  expect(left.likes).toHaveLength(1)
  for (const comment of open(writeDocument(file.reader).bytes).reader.margin.comments)
    did(file, [{ edit: 'deleteComment', comment: comment.id }], contextFrom('a'))
  expect(details(writeDocument(file.reader).bytes)).toEqual({ linked: [], durable: [], likes: [] })
})
