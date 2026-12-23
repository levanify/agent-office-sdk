import type { CellReply } from '@office/core'
import type { OutlineEntry } from './outline.ts'

export function recordedCell({ state, value, error, lastKnown, shown, asOf, formula }: CellReply): CellReply {
  return {
    state,
    ...(value === undefined ? {} : { value }),
    ...(error === undefined ? {} : { error }),
    ...(lastKnown === undefined ? {} : { lastKnown }),
    ...(shown === undefined ? {} : { shown }),
    ...(asOf === undefined ? {} : { asOf }),
    ...(formula === undefined ? {} : { formula }),
  }
}
export function recordedEntry({ place, id, title }: OutlineEntry): OutlineEntry {
  return { place, ...(id === undefined ? {} : { id }), title }
}
