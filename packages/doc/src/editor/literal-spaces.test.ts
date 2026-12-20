import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents, openSnapshot } from '../public.ts'
import { copiedHtml } from './copy-html.ts'
import { ParagraphOrder } from './paragraph-order.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

it('W08 gives HTML readers literal whitespace rules for indentation across source token boundaries [cap:DO-10]', () => {
  const file = documents.create('Whitespace', { context: shelfContext }), source = '   {\n  "n":  42  \n}  '
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Paste here' }] },
    { edit: 'setText', at: 'paragraph 1', text: { source, language: 'json', theme: 'light' } },
  ]))
  const doc = openSnapshot(done(file.save())), flow = new ParagraphOrder().body(doc), block = flow.ids[0] ?? ''
  const copy = (from: number, to: number) => copiedHtml({ doc, lostIn: () => [] }, flow, { from: { block, at: from }, to: { block, at: to } }, undefined)
  for (const html of [copy(0, source.length), copy(0, 3), copy(5, 16)]) expect(html).toMatch(/<p [^>]*white-space:\s*(?:pre-wrap|break-spaces|pre)\b/)
  expect(copy(0, source.length).replaceAll('<br>', '\n').replaceAll(/<[^>]+>/g, '').replaceAll('&quot;', '"')).toBe(source)
})
