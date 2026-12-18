import { describe, expect, it } from 'vitest'
import { openSnapshot } from '../file/snapshot.ts'
import { changeFor, guardedParts, snapshotFor } from '../read/for-role.ts'
import { everyEdit } from './every-edit.data.ts'
import { atNine, calculated, contextOf, done, openSheet } from './on-the-rich-workbook.ts'
import { stateText } from './state-text.ts'

const rich = calculated()
const secret = 'Nobody outside may read this'

describe('what people who may not edit are sent', () => {
  for (const role of ['viewer', 'commenter'] as const) {
    for (const { edit, proves, inputs } of everyEdit) it(`${proves} P05 ${edit} shows a ${role} the same as opening the spreadsheet again`, () => {
      for (const input of inputs) {
        const file = openSheet(rich), theirs = openSheet(snapshotFor(file.reader, role)), sent = changeFor(done(file.request([{ edit, ...input }], contextOf(), atNine)), role, file.reader)
        if (sent === 'open it again') continue
        theirs.replay(sent)
        expect(stateText(theirs.reader)).toBe(stateText(openSnapshot(snapshotFor(file.reader, role))))
      }
    })
  }
  it('P05 a viewer gets no notes and no comments, and a commenter gets the comments', () => {
    const file = openSheet(rich), words = (bytes: Uint8Array): string => stateText(openSnapshot(bytes))
    const changes = [{ edit: 'setNote', cell: 'Revenue!C3', text: secret }, { edit: 'addComment', at: 'Revenue!B3', text: secret }].map((edit, i) => done(file.request([edit], contextOf('u_1', `z${i}`), atNine)))
    expect(words(snapshotFor(file.reader, 'editor')).split(secret)).toHaveLength(3)
    expect(words(snapshotFor(file.reader, 'commenter')).split(secret)).toHaveLength(2)
    expect(words(snapshotFor(file.reader, 'viewer'))).not.toContain(secret)
    expect(JSON.stringify(changes.map((c) => changeFor(c, 'viewer', file.reader)))).not.toContain(secret)
    expect(guardedParts(file.reader).map((g) => [g.place, g.what, g.role])).toEqual([['Revenue!C4', 'comment', 'commenter'], ['Revenue!B3', 'comment', 'commenter'], ['Revenue!B4', 'note', 'editor'], ['Revenue!A17', 'note', 'editor'], ['Revenue!C3', 'note', 'editor']])
  })
})
