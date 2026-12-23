import { isRefusal, type DocumentCanvas } from '@office/core'
import { OfficePackage, mapElements, withAttributes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, openSnapshot, read } from '../public.ts'
import { done, host, main } from '../layout/section-widths.cases.ts'

it('W01 withholds hidden Word drawing text from object details and refuses a graph replacement [cap:CMD-DOCUMENT-DRAWING] [cap:DO-39]', () => {
  const file = documents.create('Projection', host)
  const canvas: DocumentCanvas = {
    nodes: [
      {
        id: 9,
        kind: 'rect',
        box: { x: 12, y: 12, width: 120, height: 36 },
        text: 'Quiet number',
        fill: null,
        stroke: '122034',
      },
    ],
    connectors: [],
  }
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Sales' }] },
      { edit: 'drawing', at: 'paragraph 1', change: { kind: 'create', canvas } },
    ]),
  )
  const pack = OfficePackage.open(done(file.exportOffice()).bytes)
  const root = pack.xml(main)
  if (!root) throw Error('Missing Word document')
  pack.setXml(
    main,
    mapElements(root, (e) => (e.name === 'wp:docPr' ? withAttributes(e, { hidden: 1 }) : e)),
  )
  const hidden = done(documents.importOffice(pack.save(), 'Hidden.docx', host))
  const before = done(hidden.save())
  for (const role of ['viewer', 'commenter', 'editor', 'owner'] as const) {
    const reply = read(openSnapshot(before), { role, what: 'object', place: 'picture 1', limit: 10, after: undefined })
    if (!isRefusal(reply)) expect(JSON.stringify(reply.objects)).not.toContain('Quiet number')
  }
  expect(hidden.edit([{ edit: 'drawing', at: 'picture 1', change: { kind: 'replace', canvas } }])).toHaveProperty(
    'refused',
    'not_allowed',
  )
  expect(done(hidden.save())).toEqual(before)
})
