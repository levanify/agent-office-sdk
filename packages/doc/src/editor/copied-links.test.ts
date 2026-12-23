import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { readDocument } from '../file/read-document.ts'
import { documents } from '../public.ts'
import { copiedHtml } from './copy-html.ts'
import { ParagraphOrder } from './paragraph-order.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const relations = 'word/_rels/document.xml.rels'

it('W08 F03 copies only the links of a file that a person may open [cap:DO-10]', () => {
  const file = documents.create('Links', { context: shelfContext }),
    web = 'https://example.org/report'
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Read the report' }] }]))
  done(file.edit([{ edit: 'setHyperlink', at: 'paragraph 1', to: web }]))
  const saved = OfficePackage.open(done(file.exportOffice()).bytes),
    text = saved.text(relations) ?? ''
  expect(text).toContain(web)
  const copied = (target: string): string => {
    saved.setBytes(relations, new TextEncoder().encode(text.replace(web, target)))
    const { doc } = readDocument(saved.save(), 'Links'),
      flow = new ParagraphOrder().body(doc),
      block = flow.ids[0] ?? ''
    return copiedHtml(
      { doc, lostIn: () => [] },
      flow,
      { from: { block, at: 0 }, to: { block, at: 'Read the report'.length } },
      undefined,
    )
  }
  expect(copied(web)).toContain(`href="${web}"`)
  for (const target of ['javascript:alert(1)', 'data:text/html,x', 'file:///etc/passwd', '\\\\server\\share']) {
    expect(copied(target)).toContain('Read the report')
    expect(copied(target)).not.toContain('href')
  }
})
