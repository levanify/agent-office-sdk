import { defineInverse, undoWith, type Inverse } from '@office/core'
import type { Base, BaseReader } from '../../model/records.ts'
import { applySync, checkRestore, syncTouches, transition, type Transition } from '../../model/sync.ts'

export const syncChange = Object.freeze({
  version: 1, stored: transition, touches: syncTouches, refuses: ['deleted', 'changed_since', 'invalid'] as const,
  apply: (state: Base, edit: Transition) => undoWith(restoreSync, applySync(state, edit)),
})
export const restoreSync: Inverse<BaseReader, Base, 'restoreSync', Transition> = defineInverse<BaseReader, Base>()({
  ...syncChange, name: 'restoreSync', check: checkRestore,
})
