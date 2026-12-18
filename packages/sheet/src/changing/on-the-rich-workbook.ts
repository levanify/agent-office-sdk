import { Address, ArtifactId, OpenArtifact, type Context, type LinkedRange, type Recorded } from '@office/core'
import { openSnapshot, saveSnapshot } from '../file/snapshot.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { sheet } from '../public.ts'
import { amount } from './lasting.ts'
import { richWorkbook } from './rich-workbook.ts'
import { workbookWith } from './workbook-with-more.ts'

export type OpenSheet = OpenArtifact<WorkbookReader, Workbook>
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
  const linked = (artifact: string, address: string): LinkedRange | undefined => (artifact === 'a_gone' ? undefined : {
    artifact: ArtifactId.parse(artifact), address: Address.parse(address), old: artifact === 'a_old', rows: [[{ kind: 'number', number: amount(41) }]], shown: [['41.0']], format: '0.0', revision: 2, mark: 'new',
  })
  return { ids: { next: () => `${first}${++n}` }, author, authorName: 'Ann', isOwner: author === 'u_1', now: '2026-12-19T09:00:00.000Z', upload: () => undefined, linked }
}
export function done(result: ReturnType<OpenSheet['request']>): Recorded {
  if ('refusal' in result) throw new Error(JSON.stringify(result.refusal))
  return result
}
export const copyOf = (book: WorkbookReader): WorkbookReader => openSnapshot(saveSnapshot(book))
