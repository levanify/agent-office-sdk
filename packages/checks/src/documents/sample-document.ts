import { Schema } from 'effect'
import {
  Address,
  Amount,
  ArtifactId,
  OpenArtifact,
  type Context,
  type LinkedRange,
  type RawEdit,
  type Recorded,
} from '@office/core'
import { doc, type Doc, type DocReader } from '@office/doc'

export const settling = { now: '2026-12-18T10:00:00.000Z', fresh: 'no' } as const
const png =
  'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg=='
const bytesOf = (text: string): Uint8Array => Uint8Array.from(atob(text), (c) => c.charCodeAt(0))
export function contextFrom(start: string, author = 'u_one'): Context {
  let count = 0
  return {
    ids: { next: () => `${start}${(++count).toString(36).padStart(5, '0')}` },
    author,
    authorName: 'One Person',
    now: settling.now,
    upload: (id) => (id === 'u_logo' ? bytesOf(png) : undefined),
    linked: (artifact, address): LinkedRange | undefined =>
      /^Model!C\d+$/.test(address)
        ? {
            artifact: Schema.decodeUnknownSync(ArtifactId)(artifact),
            address: Schema.decodeUnknownSync(Address)(address),
            revision: 4,
            mark: 'm1',
            format: '#,##0.0',
            rows: [[{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(48.2) }]],
            shown: [['48.2']],
            old: false,
          }
        : undefined,
  }
}
export type OpenDocument = OpenArtifact<DocReader, Doc>
export const openedFrom = (bytes: Uint8Array): OpenDocument => new OpenArtifact<DocReader, Doc>(doc, bytes)
export function did(file: OpenDocument, edits: readonly RawEdit[], context: Context): Recorded {
  const result = file.request(edits, context, settling)
  if ('refusal' in result) throw new Error(`${edits[result.index]?.edit ?? ''} was refused: ${result.refusal.message}`)
  return result
}
export const sampleSteps: readonly RawEdit[] = [
  {
    edit: 'insertBlocks',
    where: 'start',
    blocks: [
      { paragraph: 'Revenue grew in the second quarter' },
      { paragraph: 'Summary', named: 'Heading 1' },
      {
        paragraph: [
          { text: 'Margins ' },
          { text: 'widened', style: { bold: true } },
          { text: ' to 18.4% in the second half, see the ' },
          { text: 'annual report', link: 'https://example.com/report' },
          { text: '.' },
        ],
      },
      { paragraph: 'Results', named: 'Heading 1' },
      { paragraph: 'By segment', named: 'Heading 2' },
      {
        table: {
          content: [
            ['USD million', '2025', '2026'],
            ['Retail', '48.2', '56.9'],
            ['Wholesale', '39.5', '41.1'],
            ['Total', '87.7', '98.0'],
          ],
          headingRows: 1,
          totalRow: true,
        },
      },
      { paragraph: 'First step', style: { bullet: { numbers: '1.' } } },
      { paragraph: 'Second step', style: { bullet: { numbers: '1.' } } },
      { picture: { upload: 'u_logo', description: 'Logo', align: 'centre' } },
      { paragraph: 'Outlook', named: 'Heading 1' },
      { paragraph: 'Nothing changes.' },
    ],
  },
  { edit: 'addFootnote', at: 'paragraph 3', behind: '18.4%', text: 'Before one-off items' },
  {
    edit: 'setText',
    at: 'paragraph 10',
    text: [{ text: 'Net debt is ' }, { linked: { artifact: 'a_1', address: 'Model!C12' } }, { text: ' million.' }],
  },
  { edit: 'addCaption', at: 'picture 1', text: 'The logo' },
  { edit: 'insertContents', where: { before: 'Summary' } },
  {
    edit: 'setHeaderFooter',
    kind: 'footer',
    content: [{ paragraph: [{ text: 'Confidential\t\tPage ' }, { field: 'page' }] }],
  },
]
export function sampleDocument(): Uint8Array {
  const file = new OpenArtifact(doc, doc.empty('Second quarter')),
    context = contextFrom('s')
  for (const step of sampleSteps) did(file, [step], context)
  return file.save()
}
