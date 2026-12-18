import { contentsOf, copyRecordIn, withCopyRecord } from '@office/ooxml'
import { givenCopy, type GivenCopy } from '../store/given-copy.ts'
import { freshId, printOf } from '../store/together/transaction.ts'
import type { Work } from './keeper.ts'
import type { Copy } from './served-type.ts'

interface Giving { readonly artifact: string; readonly revision: number; readonly copy: Copy }
export async function markedCopy(work: Work, its: Giving, written: Uint8Array): Promise<Uint8Array> {
  const { files } = work.world, { organisation } = work.asking, contents = contentsOf(written), of = { ...its, contents: printOf(contents ?? freshId('g')) }, there = await work.tx.one(givenCopy.same, of)
  if (there !== undefined) return files.get(organisation, there.path)
  const id = freshId('g'), bytes = withCopyRecord(written, id), path = await files.put(organisation, 'given', bytes)
  if (await work.tx.tell(givenCopy.add, { ...of, id, path }) === 1) return bytes
  const first = await work.tx.one(givenCopy.same, of)
  return first === undefined ? bytes : files.get(organisation, first.path)
}
export async function copyThatCame(work: Work, came: Uint8Array): Promise<GivenCopy | 'unknown' | undefined> {
  const id = copyRecordIn(came)
  return id === undefined ? undefined : await work.tx.one(givenCopy.one, { id }) ?? 'unknown'
}
