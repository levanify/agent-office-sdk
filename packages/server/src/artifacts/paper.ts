import { change } from '../store/change.ts'
import { snapshot } from '../store/snapshot.ts'
import type { About, Work } from './keeper.ts'
import type { Paper } from './workbench.ts'

export async function paperOf(work: Work, { row, draft }: About, revision = draft?.revision ?? row.revision): Promise<Paper> {
  const { organisation } = work.asking, main = draft?.began_at ?? revision, base = { artifact: row.id, revision: main }, from = await work.tx.one(snapshot.before, base)
  if (from === undefined) throw new Error(`${row.id} has no saved file`)
  const its = await work.tx.all(change.recorded, { artifact: row.id, branch: 'main', after: from.revision, to: main })
  const more = draft === undefined ? [] : await work.tx.all(change.recorded, { artifact: row.id, branch: draft.draft_id, after: 0, to: revision }), changes = [...its, ...more].map((c) => c.recorded)
  if (changes.length !== main - from.revision + (draft === undefined ? 0 : revision)) throw new Error(`The history of ${row.id} has a gap`)
  return { title: row.title, name: `${organisation}/${row.id}/${draft?.draft_id ?? 'main'}`, type: row.type, from: from.revision, revision, snapshot: await work.world.files.get(organisation, from.path), changes }
}
