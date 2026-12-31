import { Result, Schema } from 'effect'
import { readAs, isRefusal, refuse, type Context, type Refusal, type Prepared } from '@office/core'
import { setPdfLink } from '../edits/links/set-pdf-link.ts'
import {
  changedRegions,
  visibleRegions,
  SetPdfLink,
  type RegionState,
  type RegionData,
  type Regions,
} from '../model/link-regions.ts'
import { LinkId } from '../model/links.ts'
import { pageId } from '../model/outline.ts'
import { plannedPages } from './inserted-pages.ts'
import type { ObjectBody, ObjectFile } from './objects.ts'
import type { Sheet } from './page-tree.ts'
import { pdfReference, directLinks, visibleLinks } from './page-links.ts'
import { writeRegions } from './region-objects.ts'

export function regionDraft(
  initial: RegionData,
  file: ObjectFile,
  pages: readonly Sheet[],
  bodies: readonly ObjectBody[],
  available: number,
) {
  let data = initial
  const reserved = () => {
    let last = 0
    for (const id of data.entries.keys()) last = Math.max(last, Number.parseInt(pdfReference(id), 10))
    return last
  }
  const order = plannedPages(file, pages, bodies, available, reserved)
  const boxes = new Map(pages.map((p) => [pageId(p.id), p]))
  const regions: Regions = {
    get entries() {
      return data.entries
    },
    get names() {
      return data.names
    },
    get targets() {
      return order.targets
    },
    bounds: (id) => {
      const page = order.changes.find((change) => change.id === id)
      return page === undefined ? boxes.get(id) : { left: 0, bottom: 0, right: page.width, top: page.height }
    },
    get next() {
      return Schema.decodeUnknownSync(LinkId)('l_' + order.next.slice(2))
    },
    supports: (change) =>
      change.before !== null || (data.entries.size < 4096 && Number.parseInt(pdfReference(change.id), 10) < 49999),
    apply: (change) => {
      data = changedRegions(data, change)
    },
  }
  const current = () => visibleRegions(data, order.targets)
  return {
    regions,
    pdfLinks: current,
    pageLinks: () => visibleLinks(directLinks(current())),
    links: () =>
      new Map(
        [...data.entries].flatMap(([id, item]) =>
          item.destination.kind === 'page' ? [[id, item.destination.target] as const] : [],
        ),
      ),
    repoint: (id: LinkId, target: Regions['targets'][number]) => {
      const item = data.entries.get(id)
      if (item === undefined) throw Error('Missing checked link')
      regions.apply({ id, before: item, after: { ...item, destination: { kind: 'page', target } }, anchor: null })
    },
    unchanged: () =>
      JSON.stringify([...data.entries]) === JSON.stringify([...initial.entries]) &&
      JSON.stringify([...data.names]) === JSON.stringify([...initial.names]),
    order,
    reserved,
    save: (output: Uint8Array | Refusal) => (isRefusal(output) ? output : writeRegions(output, initial, data)),
  }
}
export function regionCommand(
  state: RegionState,
  context: Context,
  current: () => number,
  apply: (ready: Prepared<RegionState>, revision: number, unchanged: boolean) => number | Refusal,
) {
  let previous: string | undefined
  return (request: SetPdfLink) => {
    const input = readAs(SetPdfLink, request)
    if (Result.isFailure(input)) return refuse('invalid', 'Enter a valid PDF link and destination')
    const key = JSON.stringify(input.success)
    const baseRevision = current()
    if (previous === key && input.success.revision + 1 === baseRevision) return baseRevision
    const ready = setPdfLink.prepare(state, input.success, { ...context, baseRevision })
    if (isRefusal(ready)) return ready
    const result = apply(ready, baseRevision, false)
    if (!isRefusal(result)) previous = key
    return result
  }
}
