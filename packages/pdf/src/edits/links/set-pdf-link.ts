import { defineEdit, placeOf, placeFrom, refuse, undoWith, type Edit, type Touch } from '@office/core'
import type { z } from 'zod'
import { inCrop, resolveRegion, RegionEdit, SetPdfLink, type RegionState } from '../../model/link-regions.ts'

export const example = Object.freeze({
  revision: 0,
  page: 1,
  region: Object.freeze({ left: 20, bottom: 30, right: 50, top: 60 }),
  destination: Object.freeze({ kind: 'named', name: 'Introduction', page: 1 }),
})
export const setPdfLink: Edit<
  RegionState,
  RegionState,
  'setPdfLink',
  z.infer<typeof SetPdfLink>,
  RegionEdit
> = defineEdit<RegionState, RegionState>()({
  name: 'setPdfLink',
  role: 'editor',
  version: 1,
  says: 'Create or update a PDF link region with a page, named destination or passive HTTP address',
  input: SetPdfLink,
  stored: RegionEdit,
  refuses: ['invalid', 'deleted', 'changed_since', 'unsupported'],
  resolve: ({ regions }, input, context) => {
    if (regions === undefined) {
      context.leaveToServer?.()
      return refuse('invalid', 'Use the original PDF to change links')
    }
    if (input.revision !== context.baseRevision) return refuse('changed_since', 'Use the revision of the PDF you read')
    return resolveRegion(regions, input)
  },
  check: ({ regions }, change) => {
    if (regions === undefined) return refuse('unsupported', 'This file cannot edit PDF links')
    const { id, before, after, anchor } = change
    const current = regions.entries.get(id) ?? null
    if (
      JSON.stringify(current) !== JSON.stringify(before) ||
      (anchor !== null && (regions.names.get(anchor.name) ?? null) !== anchor.before)
    )
      return refuse('changed_since', 'The link or destination changed')
    if (after !== null) {
      if (!inCrop(regions.bounds(after.page), after.region)) return refuse('deleted', 'The source page changed')
      if (after.destination.kind === 'page' && !regions.targets.includes(after.destination.target))
        return refuse('deleted', 'The target page changed')
      if (after.destination.kind === 'named' && anchor === null && !regions.names.has(after.destination.name))
        return refuse('deleted', 'The destination changed')
    }
    if (anchor?.after !== undefined && anchor.after !== null && !regions.targets.includes(anchor.after))
      return refuse('deleted', 'The named page changed')
    if (!regions.supports(change)) return refuse('unsupported', 'This PDF cannot save the link safely')
    return undefined
  },
  touches: (_, { id, before, after, anchor }) => {
    const extra: Touch[] = []
    if (before === null || after === null) extra.push({ writes: placeFrom('pdfLinks'), what: 'content' })
    if (after !== null) {
      extra.push({ uses: placeOf(after.page), what: 'existence' })
      if (after.destination.kind === 'page') extra.push({ uses: placeOf(after.destination.target), what: 'existence' })
    }
    if (anchor !== null) {
      extra.push({ writes: placeFrom('pdfName' + anchor.name), what: 'content' })
      if (anchor.after !== null) extra.push({ uses: placeOf(anchor.after), what: 'existence' })
    }
    return [{ writes: placeOf(id), what: 'content' }, ...extra]
  },
  apply: ({ regions }, change) => {
    regions?.apply(change)
    const { before, after, anchor } = change
    return undoWith(setPdfLink, {
      id: change.id,
      before: after,
      after: before,
      anchor: anchor === null ? null : { name: anchor.name, before: anchor.after, after: anchor.before },
    })
  },
  example,
})
