import { isRefusal, refuse, type Refusal } from '@office/core'
import { mayOpenDraft, notThere } from '../access/roles.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import { draft } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'

const isDraft = (id: string): boolean => id.startsWith('d_')
const mostNamed = 8
async function nameItsFile(work: Work, id: string): Promise<Refusal> {
  const its = await work.tx.one(draft.one, { id }), named: string[] = []
  for (const { artifact_id: file } of await work.tx.all(draftFile.of, { draft: id })) {
    const about = await work.about(file)
    if (!isRefusal(about) && mayOpenDraft(its, about) === undefined) named.push(`${JSON.stringify({ id: file, draft: id })} is "${about.row.title}"`)
  }
  return named.length === 0 ? notThere() : refuse('invalid', `This is a draft. Name its file too: ${named.slice(0, mostNamed).join(', ')}`)
}
export async function branchOf(work: Work, input: { readonly id: string; readonly draft?: string | undefined }): Promise<string | Refusal> {
  if (isDraft(input.id)) return nameItsFile(work, input.id)
  if (input.draft === undefined) return 'main'
  const main = await work.about(input.id), its = await work.tx.one(draft.one, { id: input.draft })
  return isRefusal(main) ? main : mayOpenDraft(its, main) ?? input.draft
}
export const nameOfCopy = ({ row, draft: its }: About): string => (its === undefined ? row.title : `${row.title} (draft)`)
