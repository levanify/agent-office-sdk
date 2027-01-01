import { taking, defineEdit, listOf, record, refuse, UserText } from '@office/core'
import { Schema } from 'effect'
import { At } from '../../changing/margin-asks.ts'
import { marginTouches, type MarginChange } from '../../changing/margin-changes.ts'
import { SourceId, type HasMargin, type WritesMargin } from '../../model/margin.ts'
import { marginUndo } from './put-margin-back.ts'

const Gone = record({ sources: listOf(SourceId), at: Schema.optional(UserText) })
function without(
  { margin, sourceWithout }: HasMargin,
  { sources, at }: typeof Gone.Type,
): NonNullable<MarginChange['sources']> {
  if (at === undefined) return sources.map((id) => ({ id, to: null }))
  return margin.sources
    .filter((s) => sources.some((id) => s.id === id || s.id.startsWith(`${id}x`)))
    .flatMap((source) => {
      const left = source.at === at ? [] : (sourceWithout?.(source, at) ?? [source])
      return left.length === 1 && left[0] === source
        ? []
        : [
            ...(left.some((s) => s.id === source.id) ? [] : [{ id: source.id, to: null }]),
            ...left.map((s) => ({ id: s.id, to: s })),
          ]
    })
}
export const removeSource = defineEdit<HasMargin, WritesMargin>()({
  name: 'removeSource',
  version: 1,
  role: 'editor',
  says: 'Remove sources here. Keep other citations intact.',
  input: taking({ at: At.annotate({ description: 'The place, or the ID of one source' }) }),
  stored: Gone,
  refuses: ['deleted'],
  resolve: (file, { at }) => {
    const named = file.margin.sources.filter((s) => s.id === at).map((s) => s.id),
      anchor = named.length > 0 ? undefined : file.anchorFor(at)
    if (named.length > 0) return { sources: named }
    const found =
      anchor === undefined
        ? []
        : file.margin.sources.filter((s) => without(file, { sources: [s.id], at: anchor }).some((c) => c.id === s.id))
    return anchor === undefined || found.length === 0
      ? refuse('deleted', `There is no source at ${at}`)
      : { sources: found.map((s) => s.id), at: anchor }
  },
  check: (file, gone) =>
    (
      gone.at === undefined
        ? gone.sources.every((id) => file.margin.sources.some((s) => s.id === id))
        : without(file, gone).length > 0
    )
      ? undefined
      : refuse('deleted', 'That source is not there any more. Read the file again'),
  touches: (file, gone) => marginTouches(file, { sources: without(file, gone) }),
  apply: (file, gone) => marginUndo(file, { sources: without(file, gone) }),
  example: { at: 'Revenue!B9' },
})
