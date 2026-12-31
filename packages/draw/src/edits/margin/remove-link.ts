import { Schema } from 'effect'
import { defineEdit, isRefusal, listOf, record } from '@office/core'
import { endedLinks, EndInput, endReasons, typedFromOld } from '../../changing/ending-links.ts'
import { linksThere } from '../../changing/margin-asks.ts'
import { marginTouches, type MarginChange } from '../../changing/margin-changes.ts'
import { LinkId, Source, type HasMargin, type WritesMargin } from '../../model/margin.ts'
import { marginUndo } from './put-margin-back.ts'

const Ended = record({ links: listOf(LinkId), sources: Schema.optional(listOf(Source)) })
const changeOf = ({
  links,
  sources = [],
}: {
  readonly links: readonly LinkId[]
  readonly sources?: readonly Source[] | undefined
}): MarginChange => ({
  links: links.map((id) => ({ id, to: null })),
  sources: sources.map((s) => ({ id: s.id, to: s })),
})
export const removeLink = defineEdit<HasMargin, WritesMargin>()({
  name: 'removeLink',
  version: 1,
  role: 'editor',
  says: 'Cut the connection to the other file. The number stays, as if typed',
  input: EndInput,
  stored: Ended,
  refuses: ['deleted', ...endReasons],
  resolve: (file, input, context) => {
    const ended = endedLinks(file, input, context)
    if (isRefusal(ended)) return ended
    const sources = ended.unconfirmed.flatMap(({ at }) => typedFromOld(context, at) ?? [])
    return { links: ended.links.map((l) => l.id), ...(sources.length === 0 ? {} : { sources }) }
  },
  check: (file, { links }) => linksThere(file, links),
  touches: (file, ended) => marginTouches(file, changeOf(ended)),
  apply: (file, ended) => marginUndo(file, changeOf(ended)),
  example: { at: 'Revenue!B8' },
})
