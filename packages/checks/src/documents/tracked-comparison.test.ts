import { documents, type DocumentEdit } from '@office/doc'
import { shelfContext } from '@office/draw'
import { faultsOfFile } from '@office/ooxml'
import { expect, it } from 'vitest'
import { good } from '../server/test-office.ts'
import { exchangedDocument } from './exchanged-document.ts'
import { sampleDocument } from './sample-document.ts'

const host = { context: shelfContext }
const wordsOf = (snapshot: Uint8Array): readonly string[] =>
  (good(documents.open(snapshot, host).read({ what: 'content' })).text ?? []).map(({ text }) =>
    text.replaceAll('\uFFFC', ''),
  )
const exactly = { matchCase: true, wholeWords: false } as const
const edited = (snapshot: Uint8Array, ...edits: readonly DocumentEdit[]): Uint8Array => {
  const file = documents.open(snapshot, host)
  good(file.edit(edits))
  return good(file.save())
}
const accepted = (snapshot: Uint8Array, accept = true): Uint8Array =>
  edited(snapshot, { edit: 'reviewChanges', changes: 'all', accept })
const exchanged = (): Uint8Array =>
  good(good(documents.importOffice(exchangedDocument(), 'Exchange.docx', host)).save())

it('W01 F02 tracks a comparison across links, fields, lists, sections and tables without breaking the Word file [cap:DO-61]', () => {
  const first = accepted(exchanged()),
    sample = sampleDocument()
  for (const [says, left, right, ...leftOut] of [
    [
      'a changed link, list, table and end',
      first,
      edited(
        first,
        { edit: 'replaceText', find: 'the filing', replacement: 'the new filing', ...exactly },
        { edit: 'replaceText', find: 'Close the books', replacement: 'Close all the books', ...exactly },
        { edit: 'replaceText', find: 'Closing words', replacement: 'Final words', ...exactly },
        { edit: 'insertBlocks', where: { after: 'paragraph 1' }, blocks: [{ paragraph: 'Added words' }] },
      ),
    ],
    [
      'a changed heading that a field names',
      first,
      edited(first, { edit: 'setText', at: 'paragraph 1', text: 'Findings' }),
    ],
    ['another document', first, sample, 'Group report'],
    ['another document the other way', sample, first, 'Logo', 'Before one-off items', 'Confidential\t\tPage 1'],
  ] as const) {
    const { snapshot, notes } = documents.trackComparison(left, right, host),
      { bytes } = good(documents.open(snapshot, host).exportOffice()),
      again = good(good(documents.importOffice(bytes, 'Again.docx', host)).save()),
      said = notes.filter((note) => note.endsWith('left out'))
    expect([says, wordsOf(accepted(snapshot))]).toEqual([says, wordsOf(right)])
    expect([says, wordsOf(accepted(snapshot, false)).filter((t) => t !== '')]).toEqual([
      says,
      wordsOf(left).filter((t) => t !== '' && !leftOut.some((gone) => gone === t)),
    ])
    expect([says, said.length]).toEqual([says, new Set(leftOut.map((t) => /report$|Page/.test(t))).size])
    expect([says, faultsOfFile(bytes)]).toEqual([says, []])
    expect([says, wordsOf(accepted(again))]).toEqual([says, wordsOf(right)])
  }
})
