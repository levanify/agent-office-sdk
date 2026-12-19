import { actions, isRefusal, refuse } from '@office/core'
import { locate } from '../access/location.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { change as changes } from '../store/change.ts'
import { addressOfFile, addressToReview } from './address.ts'
import { carry, type Carried } from './handler.ts'
import { branchOf } from './which-draft.ts'

async function lastChanged(work: Work, { row, held }: Opened, request: string): Promise<string | undefined> {
  const last = (await work.tx.all(changes.ofRequest, { request })).findLast((c) => c.artifact_id === row.id)
  if (last === undefined) return undefined
  await work.reach(held, last.revision - 1)
  const its = held.after(last.revision - 1).find((c) => c.revision === last.revision), { places } = its === undefined ? { places: [] } : held.file.changed(its.recorded, { read: new Set(), most })
  return (places.find((p) => p.wrote === true) ?? places[0])?.shownAt
}
const most = 40
interface Input { readonly id: string; readonly place?: string | undefined; readonly draft?: string | undefined }
export const open = (): Carried => carry(actions.open, {
  wants: (input: Input) => (input.id.startsWith('a_') && input.draft === undefined ? [{ artifact: input.id, branch: 'main', how: 'look' as const }] : []),
  run: async (work, call, input) => {
    const branch = input.id.startsWith('d_') || input.draft !== undefined ? await branchOf(work, input) : 'main'
    if (isRefusal(branch)) return branch
    if (branch !== 'main') return input.place === undefined ? { body: { url: addressToReview(call.desk.origin, input.id, branch), draft: branch } } : refuse('unsupported', 'A draft opens as a whole. Leave out the place')
    if (!input.id.startsWith('a_')) { const there = await locate(work.tx, call.who, input.id, undefined); return isRefusal(there) ? there : { body: { url: addressOfFile(call.desk.origin, input.id, input.place) } } }
    const opened = work.file(input.id), place = isRefusal(opened) || input.place !== undefined ? undefined : await lastChanged(work, opened, call.request)
    return isRefusal(opened) ? opened : { body: { url: addressOfFile(call.desk.origin, input.id, input.place ?? place), ...(place === undefined ? {} : { place }) } }
  },
})
