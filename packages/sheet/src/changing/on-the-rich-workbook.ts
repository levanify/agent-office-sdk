import { Schema } from 'effect'
import { fromBase64 } from '@office/draw'
import {
  Address,
  ArtifactId,
  PersonId,
  type Guard,
  OpenArtifact,
  type Context,
  type LinkedRange,
  type Recorded,
} from '@office/core'
import {
  faultsIn,
  formulaAt,
  madeFile,
  opened,
  reopened,
  rewritten,
  valueAt,
  written,
  type FileText,
} from '../file/made-file.ts'
import { whatLeaves } from '../file/what-leaves.ts'
import { openSnapshot, saveSnapshot } from '../file/snapshot.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { sheet } from '../public.ts'
import { amount } from './lasting.ts'
import { richWorkbook } from './rich-workbook.ts'
import { workbookWith } from './workbook-with-more.ts'

export { cameBack } from '../public.ts'
export type OpenSheet = OpenArtifact<WorkbookReader, Workbook>
export const ownerRange = { edit: 'rangePolicy', range: 'Revenue!B3:C6', grants: ['u_2'] } as const
export function policyGuard(edit: string): Guard {
  return edit === ownerRange.edit
    ? {
        principal: {
          person: Schema.decodeUnknownSync(PersonId)('u_1'),
          role: 'owner',
          via: 'person',
          member: (id) => ['u_1', 'u_2'].includes(id),
        },
      }
    : {}
}
export const atNine = { now: '2026-12-19T09:00:00', fresh: 'no' } as const
export const openSheet = (bytes: Uint8Array): OpenSheet => new OpenArtifact(sheet, bytes)
export function calculated(book: Workbook = richWorkbook()): Uint8Array {
  const file = openSheet(saveSnapshot(book))
  file.settle({ ...atNine, fresh: 'random' })
  return file.save()
}
export const calculatedWith = (more: 'pivot' | 'unknown'): Uint8Array => calculated(workbookWith(more, richWorkbook()))
export function contextOf(author = 'u_1', first = 'n'): Context {
  let n = 0
  const linked = (artifact: string, address: string): LinkedRange | undefined =>
    artifact === 'a_gone'
      ? undefined
      : {
          artifact: Schema.decodeUnknownSync(ArtifactId)(artifact),
          address: Schema.decodeUnknownSync(Address)(address),
          old: artifact === 'a_old',
          rows: [[{ kind: 'number', number: amount(41) }]],
          shown: [['41.0']],
          format: '0.0',
          revision: 2,
          mark: 'new',
        }
  return {
    ids: { next: () => `${first}${++n}` },
    author,
    authorName: 'Ann',
    isOwner: author === 'u_1',
    now: '2026-12-19T09:00:00.000Z',
    upload: (id) =>
      id === 'u_logo'
        ? fromBase64(
            'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEUlEQVR42mP4z8AARwzIHAA30QP93lYYrgAAAABJRU5ErkJggg==',
          )
        : undefined,
    linked,
  }
}
export function done(result: ReturnType<OpenSheet['request']>): Recorded {
  if ('refusal' in result) throw new Error(JSON.stringify(result.refusal))
  return result
}
export const copyOf = (book: WorkbookReader): WorkbookReader => openSnapshot(saveSnapshot(book))
export const fromFile = (text: FileText): OpenSheet => openSheet(calculated(opened(madeFile(text))))
export const again = (file: OpenSheet): OpenSheet => openSheet(calculated(reopened(file.reader)))
const otherQuotes = (text: string): string =>
  text.replace(/<[\w:]+\s[^<>]*>/g, (tag) => (tag.includes("'") ? tag : tag.replaceAll('"', "'")))
const withoutResults = (text: string): string => text.replace(/(<\/f>|<f [^<>]*\/>)<v>[^<]*<\/v>/g, '$1')
export const workedOutAgain = (file: OpenSheet): OpenSheet =>
  openSheet(calculated(opened(rewritten(written(file.reader).bytes, (text) => otherQuotes(withoutResults(text))))))
export const notCurrentIn = (file: OpenSheet): ReadonlySet<string> =>
  new Set(whatLeaves(file.reader, 'full').notCurrent.map((c) => c.place))
export const faultsOf = (file: OpenSheet): readonly string[] => faultsIn(written(file.reader).bytes)
export const shown = (file: OpenSheet, addresses: string): readonly unknown[] => {
  const book = openSnapshot(file.save())
  return addresses.split(' ').map((a) => valueAt(book, a))
}
export const formulas = (file: OpenSheet, addresses: string): readonly unknown[] => {
  const book = openSnapshot(file.save())
  return addresses.split(' ').map((a) => formulaAt(book, a))
}
