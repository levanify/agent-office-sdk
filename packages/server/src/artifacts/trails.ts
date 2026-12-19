import { deflateRawSync, inflateRawSync } from 'node:zlib'
import { placeFrom, type Place } from '@office/core'
import { change } from '../store/change.ts'
import type { About, Work } from './keeper.ts'
import type { Happened } from './served-type.ts'

export interface Trail {
  readonly follow: (place: Place, since: number) => Place | undefined
  readonly asLinked: (mark: string) => string
}
export const packedWays = (ways: string | undefined): Uint8Array | null => (ways === undefined ? null : deflateRawSync(ways, { level: 1 }))
const unpackedWays = (bytes: Uint8Array): string => inflateRawSync(bytes).toString('utf8')
async function happened(work: Work, artifact: string, branch: string, after: number, to: number, from = 0): Promise<readonly Happened[]> {
  return (await work.tx.all(change.went, { artifact, branch, after, to })).map(({ id, revision, undoes, went }) => ({ id, revision: from + revision, undoes, ways: unpackedWays(went) }))
}
export async function trailOf(work: Work, { row, draft, type }: About, least: number, more: readonly Happened[] = []): Promise<Trail> {
  const began = draft?.began_at ?? row.revision, main = await happened(work, row.id, 'main', Math.min(least, began), row.revision), own = draft === undefined ? [] : await happened(work, row.id, draft.draft_id, 0, draft.revision, began)
  const behind = type.trail([...main.filter((h) => h.revision <= began), ...own, ...more]), drafted = type.trail(own, 'back')
  return {
    follow: (place, since) => { const at = since <= began ? place : type.trail(main.filter((h) => h.revision > began && h.revision <= since), 'back')(place, 0); return at === undefined ? undefined : behind(at, Math.min(since, began)) },
    asLinked: (mark) => { const [place = '', ...said] = mark.split('|'), at = own.length === 0 || place === '' ? undefined : drafted(placeFrom(place), 0); return at === undefined ? mark : [at, ...said].join('|') },
  }
}
