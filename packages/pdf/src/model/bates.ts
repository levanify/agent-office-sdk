import { lastingText, record, refuse } from '@office/core'
import { z } from 'zod'
import { PageSelection } from './page-furniture.ts'

const fields = z.strictObject({
  pages: PageSelection,
  prefix: z
    .string()
    .max(24)
    .regex(/^[A-Za-z0-9._-]*$/),
  start: z.int().min(0).max(999990000),
  padding: z.int().min(1).max(9),
})
export const BatesInput = fields.readonly()
export const Bates = fields.extend({ revision: z.int().nonnegative() })
export type Bates = z.input<typeof Bates>
export const BatesCommand = fields.extend({ edit: z.literal('bates') })
const entry = record({
  id: lastingText('PageReference', 10, /^[1-9][0-9]{0,4} 0 R$/),
  label: lastingText('BatesLabel', 33, /^[A-Za-z0-9._-]{0,32}[0-9]$/),
})
export const Labels = z.array(entry).min(1).max(1000).readonly()
export type Labels = z.output<typeof Labels>
export const BatesUpdate = record({ entries: Labels, append: z.boolean() })
export type BatesUpdate = z.output<typeof BatesUpdate>
export const formatLabel = (prefix: string, value: number, padding: number) =>
  prefix + String(value).padStart(padding, '0')
const collision = () => refuse('changed_since', 'A Bates label or selected page is already in use')
export function allocate(pages: readonly { readonly id: string }[], request: z.output<typeof BatesInput>) {
  const selected = request.pages === 'all' ? undefined : new Set<string>(request.pages)
  if (request.pages !== 'all' && selected?.size !== request.pages.length)
    return refuse('invalid', 'Choose each PDF page once')
  const targets = pages.filter((item) => selected?.has(item.id) !== false)
  if (selected !== undefined && selected.size !== targets.length)
    return refuse('deleted', 'A selected page was removed')
  if (targets.length > 1000) return refuse('invalid', 'Choose up to 1,000 pages for Bates numbering')
  return BatesUpdate.parse({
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
    return Labels.parse([...prior, ...entries])
  }
  const removing = new Map(entries.map((item) => [item.id, item.label]))
  const remaining = prior.filter((item) => removing.get(item.id) !== item.label)
  if (prior.length - remaining.length !== entries.length)
    return refuse('changed_since', 'The assigned Bates labels changed')
  return remaining.length === 0 ? undefined : Labels.parse(remaining)
}
