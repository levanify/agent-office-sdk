import { actions, isRefusal } from '@office/core'
import { locate } from '../access/location.ts'
import { addressOfFile } from './address.ts'
import { carry, type Carried } from './handler.ts'

interface Input { readonly id: string; readonly place?: string | undefined }
export const open = (): Carried => carry(actions.open, {
  wants: (input: Input) => (input.id.startsWith('a_') ? [{ artifact: input.id, branch: 'main', how: 'look' as const }] : []),
  run: async (work, call, input) => {
    const there = input.id.startsWith('a_') ? work.file(input.id) : await locate(work.tx, call.who, input.id, undefined)
    return isRefusal(there) ? there : { body: { url: addressOfFile(call.desk.origin, input.id, input.place) } }
  },
})
