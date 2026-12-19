import { isRefusal, type Refusal } from '@office/core'
import { artifact } from '../store/artifact.ts'
import { snapshot } from '../store/snapshot.ts'
import { firstEntries } from './entries.ts'
import type { Work } from './keeper.ts'
import { writeLinks } from './links.ts'
import { zonedNow } from './save.ts'
import { copySources } from './source-files.ts'
import type { Beginning, Begun } from './workbench.ts'

export interface Start extends Begun { readonly on: string }
export async function startOf(work: Work, workspace: string, type: string, which: string, from: () => Promise<Beginning | Refusal>): Promise<Start | Refusal> {
  const now = await zonedNow(work, workspace), begun = await work.apart('begin', `${which} ${now.slice(0, 10)}`, async () => {
    const its = await from()
    return isRefusal(its) ? its : { takes: { type, from: its, now }, revision: 0 }
  })
  return isRefusal(begun) ? begun : { ...begun.made, on: now.slice(0, 10) }
}
export async function begin(work: Work, id: string, { snapshot: bytes, entries, links, cites, signed, on }: Start, original: { readonly path: string; readonly name: string } | undefined): Promise<void> {
  const path = await work.world.files.put(work.asking.organisation, id, bytes)
  await work.tx.tell(snapshot.add, { artifact: id, revision: 0, path, size: bytes.length })
  await work.tx.tell(artifact.began, { id, on: signed ? null : on, original: original?.path ?? null, name: original?.name ?? null, signature: signed ? 'holds' : 'none' })
  await writeLinks(work, id, links)
  await copySources(work, id, cites)
  await firstEntries(work, id, 0, entries)
}
