import { Schema } from 'effect'
import { ArtifactId, isRefusal, refuse, type Refusal } from '@office/core'
import { needs, notThere } from '../access/roles.ts'
import type { Start } from '../artifacts/begin.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import { paperOf } from '../artifacts/paper.ts'
import type { Beginning } from '../artifacts/workbench.ts'
import type { Found, Input } from './file-reading.ts'

async function comparable(work: Work, id: string): Promise<About | Refusal> {
  const about = id.startsWith('a_') ? await work.about(id) : notThere()
  if (isRefusal(about)) return about
  if (about.role === undefined || about.row.gone) return notThere()
  return (
    needs(about.role, 'editor') ??
    (about.type.comparing === undefined
      ? refuse(
          'invalid',
          `Only documents can be set beside each other, and "${about.row.title}" is not one. Read the same places of both files instead`,
        )
      : about)
  )
}
export async function comparedFiles(
  work: Work,
  { row }: About,
  { categories, after, limit }: Input,
  second: string,
): Promise<Found | Refusal> {
  const left = await comparable(work, row.id),
    right = isRefusal(left) ? left : await comparable(work, second)
  if (isRefusal(left)) return left
  if (isRefusal(right)) return right
  const compared = await work.apart('compareFiles', '', async () => ({
    takes: { left: await paperOf(work, left), right: await paperOf(work, right), categories },
    revision: left.row.revision,
  }))
  if (isRefusal(compared)) return compared
  const { differences, notCompared } = compared.made,
    from = Number(after ?? 0),
    end = from + limit
  if (!Number.isSafeInteger(from) || from < 0) return refuse('invalid', 'Send "after" as the last reply gave it')
  return {
    revision: compared.revision,
    body: {
      comparedRevision: right.row.revision,
      differenceCount: differences.length,
      differences: differences.slice(from, end),
      ...(notCompared.length === 0
        ? {}
        : { notCompared: [`Pictures, charts, drawings and equations were not compared in ${notCompared.join(', ')}`] }),
      ...(differences.length > end ? { next: String(end) } : {}),
    },
  }
}
export interface Compared extends Start {
  readonly also: readonly string[]
  readonly origin: string
}
export async function comparedContent(
  work: Work,
  start: (which: string, its: () => Promise<Beginning | Refusal>) => Promise<Start | Refusal>,
  { from, comparedWith, title }: { readonly from: string; readonly comparedWith: string; readonly title: string },
): Promise<Compared | Refusal> {
  const left = await comparable(work, from),
    right = isRefusal(left) ? left : await comparable(work, comparedWith),
    { who } = work.asking
  if (isRefusal(left)) return left
  if (isRefusal(right)) return right
  if (who === undefined) return notThere()
  const made = await start('compared', async () => ({
    kind: 'compared',
    left: await paperOf(work, left),
    right: await paperOf(work, right),
    from: Schema.decodeUnknownSync(ArtifactId)(right.row.id),
    title,
    author: { id: who.person_id, name: who.person },
  }))
  return isRefusal(made)
    ? made
    : { ...made, also: ['Only you can open this comparison. Share it to let others in'], origin: right.row.id }
}
