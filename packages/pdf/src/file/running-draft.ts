import { isRefusal, type Refusal } from '@office/core'
import type { FurnitureState, FurnitureUpdate, Template } from '../model/page-furniture.ts'
import type { Edition } from './pdf-draft.ts'
import type { arrange } from './page-changes.ts'
import { withRunning } from './running-content.ts'

export function runningDraft(edition: Edition | Refusal, template: Template | null) {
  if (template === null || isRefusal(edition)) return edition
  return { ...edition, running: true, save: () => withRunning(edition.save(), template) }
}
export function runningOrder(result: ReturnType<typeof arrange>, template: Template | null) {
  if (template === null || isRefusal(result)) return result
  const bytes = withRunning(result.bytes, template)
  return isRefusal(bytes) ? bytes : { ...result, bytes }
}
interface Current {
  readonly bare: Uint8Array
  readonly template: Template | null
}
export function furnitureOf<T extends Current>(
  source: () => T,
  open: (bytes: Uint8Array) => T | Refusal,
  apply: (next: T) => void,
): NonNullable<FurnitureState['furniture']> {
  let saved: { readonly previous: T; readonly change: FurnitureUpdate; readonly next: T } | undefined
  function prepare(change: FurnitureUpdate) {
    const previous = source()
    if (previous === saved?.previous && change === saved.change) return saved
    const bytes = withRunning(previous.bare, change.after)
    if (isRefusal(bytes)) return bytes
    const next = open(bytes)
    if (isRefusal(next)) return next
    saved = { previous, change, next }
    return saved
  }
  return {
    get template() {
      return source().template
    },
    check: (change) => {
      const result = prepare(change)
      return isRefusal(result) ? result : undefined
    },
    apply: (change) => {
      const result = prepare(change)
      if (isRefusal(result)) throw Error('Missing checked PDF running text change')
      apply(result.next)
      saved = undefined
    },
  }
}
