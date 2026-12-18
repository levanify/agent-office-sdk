import { actions, isRefusal, refuse } from '@office/core'
import { locate } from '../access/location.ts'
import { addressOfFile, addressToReview } from './address.ts'
import { carry, type Carried } from './handler.ts'
import { branchOf } from './which-draft.ts'

interface Input { readonly id: string; readonly place?: string | undefined; readonly draft?: string | undefined }
export const open = (): Carried => carry(actions.open, {
  wants: (input: Input) => (input.id.startsWith('a_') && input.draft === undefined ? [{ artifact: input.id, branch: 'main', how: 'look' as const }] : []),
  run: async (work, call, input) => {
    const branch = input.id.startsWith('d_') || input.draft !== undefined ? await branchOf(work, input) : 'main'
    if (isRefusal(branch)) return branch
    if (branch !== 'main') return input.place === undefined ? { body: { url: addressToReview(call.desk.origin, input.id, branch), draft: branch } } : refuse('unsupported', 'A draft opens as a whole. Leave out the place')
    const there = input.id.startsWith('a_') ? work.file(input.id) : await locate(work.tx, call.who, input.id, undefined)
    return isRefusal(there) ? there : { body: { url: addressOfFile(call.desk.origin, input.id, input.place) } }
  },
})
