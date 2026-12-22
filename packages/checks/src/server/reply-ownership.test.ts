import { pdfPages } from '@office/server'
import { expect, it } from 'vitest'
import { sent } from './changed-in-office.ts'
import { pdfPlace } from './pdf-edits.ts'
import { selectablePdf } from './selectable-pdf.cases.ts'
import { agentOf, company, idIn, joins, openOffice, type Caller } from './test-office.ts'

it('E08 keeps a PDF reply and its undo under the correct commenter when a colleague reads the thread [cap:ACTION-UNDO] [cap:PD-34] [cap:CMD-PDF-REPLY-ANNOTATION]', async () => {
  const { place, port } = await pdfPlace()
  const office = openOffice(place, { types: [pdfPages()], origin: 'http://127.0.0.1:' + port })
  try {
    await office.listen({ port })
    const team = await company(office, 'proofing')
    const author = await agentOf(await joins(office, team, 'author', 'commenter'))
    const peer = await agentOf(await joins(office, team, 'peer', 'commenter'))
    const editor = await agentOf(await joins(office, team, 'editor', 'editor'))
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Reviews',
        in: team.shared,
        from: await sent(team.boss, 'Reviews.pdf', selectablePdf()),
      }),
    )
    await editor.edit(id, [
      {
        edit: 'stamp',
        template: 'DRAFT',
        date: '2024-02-29',
        page: 1,
        revision: 0,
        box: { x: 10, y: 12, width: 72, height: 30 },
      },
    ])
    const reply = idIn(
      await author.edit(id, [{ edit: 'replyAnnotation', annotation: 'a_1', revision: 1, reply: 'Recheck price' }]),
      'change',
    )
    const read = () => peer.do('fetch', { id, what: 'object', place: 'pdf.reviews 1' })
    const undo = (who: Caller, change: string) => who.send('undo', { of: [change], changeId: who.changeId() })
    const written = { objects: [{ pdf: { review: { entries: [{ author: 'author', reply: 'Recheck price' }] } } }] }
    const empty = { objects: [{ pdf: { review: { entries: [] } } }] }
    expect(await read()).toMatchObject({ revision: 2, ...written })
    expect(await undo(peer, reply)).toMatchObject({ refused: 'not_allowed' })
    expect(await read()).toMatchObject({ revision: 2, ...written })
    const back = idIn(await author.do('undo', { of: [reply] }), 'change')
    expect(await read()).toMatchObject({ revision: 3, ...empty })
    expect(await undo(peer, back)).toMatchObject({ refused: 'not_allowed' })
    expect(await read()).toMatchObject({ revision: 3, ...empty })
    const again = idIn(await author.do('undo', { of: [back] }), 'change')
    expect(await read()).toMatchObject({ revision: 4, ...written })
    expect(await undo(editor, again)).toMatchObject({ status: 'done' })
    expect(await read()).toMatchObject({ revision: 5, ...empty })
  } finally {
    await office.close()
    await place.drop()
  }
})
