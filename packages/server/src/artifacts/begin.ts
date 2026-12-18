import { artifact } from '../store/artifact.ts'
import { snapshot } from '../store/snapshot.ts'
import { isRefusal, type Refusal } from '@office/core'
import { renewEntries } from './entries.ts'
import type { Opened, Work } from './keeper.ts'
import { keepLinks } from './links.ts'
import type { Served } from './open-file.ts'
import { zonedNow } from './save.ts'

function settledAnew(type: Served, bytes: Uint8Array, now: string): Uint8Array {
  const file = type.open(bytes)
  file.settle({ now, fresh: 'day' })
  return file.save()
}
export async function begin(work: Work, id: string, workspace: string, type: Served, bytes: Uint8Array, original: string | null): Promise<Opened | Refusal> {
  const now = await zonedNow(work, workspace), ready = settledAnew(type, bytes, now), { organisation } = work.asking
  const path = await work.world.files.put(organisation, id, ready)
  await work.tx.tell(snapshot.add, { artifact: id, revision: 0, path, size: ready.length })
  await work.tx.tell(artifact.began, { id, on: now.slice(0, 10), original })
  const opened = await work.openNew(id, 'main')
  if (isRefusal(opened)) return opened
  await keepLinks(work, opened)
  await renewEntries(work, opened)
  return opened
}
