import { listOf, taking, lastingText, record, refuse, ownData } from '@office/core'
import { Schema } from 'effect'
import { PageSelection } from './page-furniture.ts'

const fields = record({
  pages: PageSelection,
  prefix: Schema.String.check(Schema.isMaxLength(24), Schema.isPattern(/^[A-Za-z0-9._-]*$/)),
  start: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(999990000)),
  padding: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(9)),
})
export const BatesInput = fields
export const Bates = taking({ ...fields.fields, revision: Schema.Natural })
export type Bates = typeof Bates.Encoded
export const BatesCommand = taking({ ...fields.fields, edit: Schema.Literal('bates') })
const entry = record({
  id: lastingText('PageReference', 10, /^[1-9][0-9]{0,4} 0 R$/),
  label: lastingText('BatesLabel', 33, /^[A-Za-z0-9._-]{0,32}[0-9]$/),
})
export const Labels = listOf(entry).check(Schema.isMinLength(1), Schema.isMaxLength(1000))
const readLabels = ownData(Labels)
export type Labels = typeof Labels.Type
export const BatesUpdate = record({ entries: Labels, append: Schema.Boolean })
const readBatesUpdate = ownData(BatesUpdate)
export type BatesUpdate = typeof BatesUpdate.Type
export const formatLabel = (prefix: string, value: number, padding: number) =>
  prefix + String(value).padStart(padding, '0')
const collision = () => refuse('changed_since', 'A Bates label or selected page is already in use')
export function allocate(pages: readonly { readonly id: string }[], request: typeof BatesInput.Type) {
  const selected = request.pages === 'all' ? undefined : new Set<string>(request.pages)
  if (request.pages !== 'all' && selected?.size !== request.pages.length)
    return refuse('invalid', 'Choose each PDF page once')
  const targets = pages.filter((item) => selected?.has(item.id) !== false)
  if (selected !== undefined && selected.size !== targets.length)
    return refuse('deleted', 'A selected page was removed')
  if (targets.length > 1000) return refuse('invalid', 'Choose up to 1,000 pages for Bates numbering')
  return readBatesUpdate({
    entries: targets.map(({ id }, i) => ({
      id,
      label: formatLabel(request.prefix, request.start + i, request.padding),
    })),
    append: true,
  })
}
export function numberedPages<T extends { readonly id: string }>(pages: readonly T[], entries: Labels | undefined) {
  if (entries === undefined) return pages
  const labels = new Map<string, string>(entries.map((item) => [item.id, item.label]))
  if (labels.size !== entries.length || new Set(labels.values()).size !== entries.length) return collision()
  const available = new Set(pages.map((item) => item.id))
  if (entries.some((item) => !available.has(item.id)))
    return refuse('deleted', 'Undo the Bates assignment before removing a numbered page')
  return pages.map((page) => {
    const bates = labels.get(page.id)
    return bates === undefined ? page : { ...page, bates }
  })
}
export function applyLabels(current: Labels | undefined, { entries, append }: BatesUpdate) {
  const prior = current ?? []
  if (append) {
    if (prior.length + entries.length > 1000) return refuse('invalid', 'Use at most 1,000 Bates labels in one file')
    return readLabels([...prior, ...entries])
  }
  const removing = new Map(entries.map((item) => [item.id, item.label]))
  const remaining = prior.filter((item) => removing.get(item.id) !== item.label)
  if (prior.length - remaining.length !== entries.length)
    return refuse('changed_since', 'The assigned Bates labels changed')
  return remaining.length === 0 ? undefined : readLabels(remaining)
}
