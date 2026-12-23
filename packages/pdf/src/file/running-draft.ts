import { isRefusal, type Refusal } from '@office/core'
import { applyLabels, type BatesUpdate } from '../model/bates.ts'
import { changeStamp, type StampUpdate, type Markings } from '../model/watermark.ts'
import type { FurnitureState, FurnitureUpdate } from '../model/page-furniture.ts'
import type { Edition } from './pdf-draft.ts'
import type { arrange } from './page-changes.ts'
import { withRunning } from './running-content.ts'

export function runningDraft(edition: Edition | Refusal, markings: Markings) {
  if (
    (markings.template === null && markings.watermarks.length === 0 && markings.bates === undefined) ||
    isRefusal(edition)
  )
    return edition
  return { ...edition, running: true, save: () => withRunning(edition.save(), markings) }
}
export function runningOrder(result: ReturnType<typeof arrange>, markings: Markings) {
  if (
    (markings.template === null && markings.watermarks.length === 0 && markings.bates === undefined) ||
    isRefusal(result)
  )
    return result
  const bytes = withRunning(result.bytes, markings)
  return isRefusal(bytes) ? bytes : { ...result, bytes }
}
interface Current {
  readonly bare: Uint8Array
  readonly markings: Markings
}
export function furnitureOf<T extends Current>(
  source: () => T,
  open: (bytes: Uint8Array) => T | Refusal,
  apply: (next: T) => void,
): NonNullable<FurnitureState['furniture']> {
  let saved:
    { readonly previous: T; readonly change: FurnitureUpdate | StampUpdate | BatesUpdate; readonly next: T } | undefined
  function prepare(change: FurnitureUpdate | StampUpdate | BatesUpdate) {
    const previous = source()
    if (previous === saved?.previous && change === saved.change) return saved
    const { template, watermarks } = previous.markings
    const bates = 'entries' in change ? applyLabels(previous.markings.bates, change) : previous.markings.bates
    if (isRefusal(bates)) return bates
    const nextMarkings =
      'entries' in change
        ? { template, watermarks, bates }
        : 'layer' in change
          ? { template, watermarks: changeStamp(watermarks, change), bates }
          : { template: change.after, watermarks, bates }
    const bytes = withRunning(previous.bare, nextMarkings)
    if (isRefusal(bytes)) return bytes
    const next = open(bytes)
    if (isRefusal(next)) return next
    saved = { previous, change, next }
    return saved
  }
  return {
    get template() {
      return source().markings.template
    },
    get bates() {
      return source().markings.bates
    },
    get watermarks() {
      return source().markings.watermarks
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
