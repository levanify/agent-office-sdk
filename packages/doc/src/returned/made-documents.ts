import { Schema } from 'effect'
import {
  Address,
  Amount,
  ArtifactId,
  OpenArtifact,
  type ArtifactType,
  type CameBack,
  type Context,
  type LinkedRange,
  type RawEdit,
  type Recorded,
} from '@office/core'
import { openSnapshot, saveSnapshot } from '../file/snapshot.ts'
import { readDocument } from '../file/read-document.ts'
import { writeDocument } from '../file/write-document.ts'
import { fromBase64 } from '../model/base64.ts'
import type { Doc, DocReader } from '../model/doc.ts'
import { cameBack } from './came-back.ts'
import { savedByWord, type Habits } from './word-saves.ts'

const now = '2026-12-18T10:00:00.000Z',
  settling = { now, fresh: 'no' } as const
const png =
    'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg==',
  other = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
export function contextOf(start: string, name = 'One Person'): Context {
  let count = 0
  return {
    ids: { next: () => `${start}${(++count).toString(36).padStart(5, '0')}` },
    author: 'u_one',
    authorName: name,
    now,
    upload: (id) => (id === 'u_logo' ? fromBase64(png) : id === 'u_other' ? fromBase64(other) : undefined),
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
export function does(file: OpenDocument, edits: readonly RawEdit[], context: Context): Recorded {
  const result = file.request(edits, context, settling)
  if ('refusal' in result) throw new Error(`${edits[result.index]?.edit ?? ''} was refused: ${result.refusal.message}`)
  return result
}
export type DocumentType = ArtifactType<string, DocReader, Doc>
export function madeDocument(type: DocumentType, edits: readonly RawEdit[]): Uint8Array {
  const file = new OpenArtifact(type, type.empty('Second quarter')),
    context = contextOf('s')
  for (const edit of edits) does(file, [edit], context)
  return file.save()
}
export const report: readonly RawEdit[] = [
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
      { paragraph: 'Nothing changes before the end of the year.' },
    ],
  },
  { edit: 'addFootnote', at: 'paragraph 3', behind: '18.4%', text: 'Before one-off items' },
  {
    edit: 'setText',
    at: 'paragraph 10',
    text: [
      { text: 'Net debt is ' },
      { linked: { artifact: 'a_1', address: 'Model!C12' } },
      { text: ' million at the end of June.' },
    ],
  },
  { edit: 'addCaption', at: 'picture 1', text: 'The logo' },
  {
    edit: 'setHeaderFooter',
    kind: 'footer',
    content: [{ paragraph: [{ text: 'Confidential\t\tPage ' }, { field: 'page' }] }],
  },
]
export const givenOut = (mine: Uint8Array, copy?: 'clean'): Uint8Array =>
  writeDocument(openSnapshot(mine), copy === undefined ? undefined : { copy }).bytes
export function editedInOffice(
  type: DocumentType,
  gave: Uint8Array,
  edits: readonly RawEdit[],
  name?: string,
): Uint8Array {
  const file = new OpenArtifact(type, saveSnapshot(readDocument(gave, 'Second quarter').doc)),
    context = contextOf('w', name)
  for (const edit of edits) does(file, [edit], context)
  return writeDocument(file.reader).bytes
}
export interface Returned {
  readonly mine: Uint8Array
  readonly gave: Uint8Array
  readonly came: Uint8Array
  readonly start?: string
}
export function compared({ mine, gave, came, start = 'r' }: Returned): CameBack {
  const told = cameBack({ mine, gave, came, name: 'Second quarter.docx', now, ids: contextOf(start).ids })
  if (!('edits' in told)) throw new Error(told.message)
  return told
}
export function accepted(type: DocumentType, mine: Uint8Array, edits: CameBack['edits']): OpenDocument {
  const file = new OpenArtifact(type, mine),
    done = file.accept(edits, settling, {}, 'undo')
  if ('refusal' in done) throw new Error(`Edit ${done.index} was refused: ${done.refusal.message}`)
  return file
}
export interface Taken {
  readonly told: CameBack
  readonly file: OpenDocument
  readonly mine: Uint8Array
  readonly gave: Uint8Array
  readonly came: Uint8Array
}
export function taken(
  type: DocumentType,
  mine: Uint8Array,
  change: (gave: Uint8Array) => Uint8Array,
  habits?: Habits,
  copy?: 'clean',
): Taken {
  const gave = givenOut(mine, copy),
    came = savedByWord(change(gave), habits),
    told = compared({ mine, gave, came })
  return { told, file: accepted(type, mine, told.edits), mine, gave, came }
}
export const nothingToTake: Readonly<CameBack> = { edits: [], asks: [], twins: [], notes: [] }
