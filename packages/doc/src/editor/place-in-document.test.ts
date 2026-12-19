import { expect, it } from 'vitest'
import { OpenArtifact } from '@office/core'
import { inFileOrder } from '@office/draw/editor'
import { doc } from '../public.ts'
import { contextOf, does, madeDocument, report, type OpenDocument } from '../returned/made-documents.ts'
import { checksOf } from './doc-checks.ts'
import { placeInDocument } from './place-in-document.ts'

const opened = (edits: Parameters<typeof does>[1]): OpenDocument => { const file = new OpenArtifact(doc, madeDocument(doc, report)), context = contextOf('t'); for (const edit of edits) does(file, [edit], context); return file }
const number = { artifact: 'a_1', address: 'Model!C13' }
it('S04 linked numbers stand in the order of the document, with the words beside them or their cell', () => {
  const { reader } = opened([
    { edit: 'linkTo', at: 'table 1 C4', ...number }, { edit: 'linkTo', at: 'table 1 B3', ...number }, { edit: 'setText', at: 'paragraph 1', text: [{ text: 'Revenue grew to ' }, { linked: number }, { text: ' and then to ' }, { linked: number }] },
    { edit: 'linkTo', at: 'table 1 C2', ...number }, { edit: 'setHeaderFooter', kind: 'footer', content: [{ paragraph: [{ text: 'Total ' }, { linked: number }] }] },
  ]), said = inFileOrder(reader.margin.links, (at) => placeInDocument(reader, at)), shown = reader.margin.links.find((l) => reader.addressOf(l.at)?.startsWith('table 1 C4') === true)?.shown ?? ''
  expect(said.map((l) => l.said)).toEqual([`Revenue grew to ${shown} and then to ${shown}`, `Revenue grew to ${shown} and then to ${shown}`, 'Table 1, C2', 'Table 1, B3', 'Table 1, C4', expect.stringMatching(/^Net debt is /), `Footer, Total ${shown}`])
})
it('W09 comments and sources say the words that they belong to', () => {
  const { reader } = opened([{ edit: 'addComment', at: 'picture 1', text: 'Which logo?' }, { edit: 'addComment', at: 'table 1', text: 'Last year?' }, { edit: 'addComment', at: 'paragraph 3 "widened"', text: 'Sure?' }, { edit: 'addComment', at: 'footnote 1', text: 'Which?' }, { edit: 'addComment', at: 'paragraph 1', text: 'All of it?' }])
  expect(inFileOrder(reader.margin.comments, (at) => placeInDocument(reader, at)).map((c) => c.said)).toEqual(['Revenue grew in the second quarter', expect.stringMatching(/^Margins widened to 18\.4% .*\u2026$/), 'Table 1', 'Picture 1', 'Footnote 1, Before one-off items'])
})
it('L06 the list of things to check names places as a person does', () => {
  const titles = checksOf(opened([]).reader, []).flatMap((list) => list.places.map((p) => p.title))
  expect(titles).toContain('Table 1, B2')
  expect(titles.filter((t) => /\/|paragraph \d/i.test(t))).toEqual([])
})
