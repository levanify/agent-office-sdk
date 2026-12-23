import { LocalSession } from '@office/core'
import { expect, it } from 'vitest'
import { doc, documents, openSnapshot } from '../../public.ts'
import { done, host } from '../../layout/section-widths.cases.ts'

function withCaptions() {
  const file = documents.create('Two tables', host)
  const table = (cell: string) => ({ table: { headingRows: 0, totalRow: false, content: [[cell]] } })
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          { paragraph: 'Results', named: 'Heading 1' },
          table('North'),
          { paragraph: 'Between' },
          table('South'),
        ],
      },
      { edit: 'addCaption', at: 'table 1', text: 'North sales' },
      { edit: 'addCaption', at: 'table 2', text: 'South sales' },
    ]),
  )
  return new LocalSession(doc, done(file.save()), host)
}
function texts(session: ReturnType<typeof withCaptions>) {
  const reader = openSnapshot(done(session.save()))
  return reader.paragraphs.map((p) => reader.inline(p).text.split('\t')[0])
}

it('W06 lists the captions of one kind instead of the headings [cap:CMD-DOCUMENT-INSERT-CONTENTS]', () => {
  const session = withCaptions(),
    before = texts(session)
  session.applyBatch([{ edit: 'insertContents', where: 'end', label: 'Table', title: 'Table list' }])
  expect(texts(session)).toEqual([...before, 'Table list', 'Table 1: North sales', 'Table 2: South sales'])
  done(session.undo())
  expect(texts(session)).toEqual(before)
})
