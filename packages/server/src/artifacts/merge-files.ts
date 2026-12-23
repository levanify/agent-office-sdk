import { isRefusal, refuse, type actions, type Refusal } from '@office/core'
import { mergeProblem } from '@office/doc'
import type { PictureCutter } from '@office/draw'
import { faultsOfFile, type Fault } from '@office/ooxml'
import type { z } from 'zod'
import type { Paper } from './file-tasks.ts'
import type { OpenFile } from './open-file.ts'
import type { NotCurrent, PlacedLink } from './served-type.ts'

type Job = Extract<
  NonNullable<z.output<typeof actions.download.input>['mergeJob']>,
  { readonly action: 'document.mailMerge' }
>
export interface MergeInputs {
  readonly of: Paper
  readonly first: number
  readonly recipients: Job['recipients']
  readonly room: number
}
export interface MergeFiles {
  readonly files: readonly { readonly row: number; readonly bytes: Uint8Array }[]
  readonly refused: readonly { readonly row: number; readonly refused: string; readonly message: string }[]
  readonly faults: readonly Fault[]
  readonly links: readonly PlacedLink[]
  readonly notCurrent: readonly NotCurrent[]
}
interface Hands {
  readonly open: (snapshot: Uint8Array) => OpenFile
  readonly withCuts: <T>(run: (cut: PictureCutter) => T) => Promise<T>
}
const now = '1970-01-01T00:00:00.000Z'
export async function mergeFiles(
  { of, first, recipients, room }: MergeInputs,
  template: OpenFile,
  { open, withCuts }: Hands,
): Promise<MergeFiles | Refusal> {
  if (template.restrictions() !== undefined)
    return refuse('not_allowed', 'Remove active editing restrictions before a merge')
  const snapshot = template.save(),
    problem = mergeProblem(snapshot),
    files: MergeFiles['files'][number][] = [],
    refused: MergeFiles['refused'][number][] = [],
    faults: Fault[] = []
  if (problem !== undefined) return problem
  let left = room,
    notCurrent: readonly NotCurrent[] = []
  for (const [i, { values }] of recipients.entries()) {
    const row = first + i,
      copy = open(snapshot)
    let n = 0
    const made = copy.request(
      [{ edit: 'populate', values, requireAll: true }],
      {
        ids: { next: () => `merge${++n}` },
        author: 'merge',
        now,
        upload: () => undefined,
        linked: () => undefined,
      },
      { now, fresh: 'no' },
    )
    if ('refusal' in made) {
      refused.push({ row, refused: made.refusal.refused, message: made.refusal.message })
      continue
    }
    const written = await withCuts((cut) =>
      copy.writeOffice({ copy: 'clean', format: 'office', place: undefined, cut, title: of.title }),
    )
    if (isRefusal(written)) return written
    const { bytes } = written
    left -= bytes.length
    if (left < 0) return refuse('too_large', 'These files are larger than 48 MiB together. Merge fewer recipients')
    files.push({ row, bytes })
    faults.push(...faultsOfFile(bytes))
    notCurrent = written.notCurrent
  }
  return { files, refused, faults, notCurrent, links: template.linksShown('viewer', undefined) }
}
