import { bookmarkName, destination } from '../../model/named-bookmarks.ts'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { element } from '@office/ooxml'
import { Schema } from 'effect'
import { bookmarkOn, wholeOfParagraph } from '../../model/bookmarks.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { paragraphsIn } from '../../model/flow.ts'
import { relinked } from '../../model/link-tree.ts'
import { Making } from '../../model/making.ts'
import { At, found, stretchAt, textAt, TextPart, type FoundBlock, type Invalid } from '../../model/targets.ts'
import { restyled } from '../../model/text-changes.ts'
import { spreadOver } from '../../model/text-steps.ts'
import { idOf, put, setting } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

function targetOf(doc: DocReader, address: string): FoundBlock | Invalid {
  const at = found(doc, address)
  if (isRefusal(at))
    return refuse(
      'invalid',
      `"${address}" is not a web page, an email address or a place in this document. A web page begins with https://`,
    )
  if (doc.blockAt(at.id) === undefined)
    return refuse('invalid', 'A link leads to a paragraph, a heading or a table in the text')
  const [first] = at.element.name === 'w:p' ? [at.element] : paragraphsIn([at.element]),
    id = first === undefined ? undefined : idOf(first)
  return first === undefined || id === undefined
    ? refuse('invalid', `There is nothing at ${address} to lead to`)
    : { id, element: first, spot: { block: id } }
}
export const setHyperlink = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setHyperlink',
  says: 'Makes words lead to a web page, an email address or a place in this document. null removes the link and keeps the words',
  input: taking({
    at: At,
    part: Schema.optional(TextPart),
    to: Schema.NullOr(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(4_000))).annotate({
      description: 'https://..., mailto:..., or a place such as a heading or "table 2"',
    }),
    tip: Schema.optional(Schema.String.check(Schema.isMaxLength(255))),
  }),
  resolve: (doc, input, context) => {
    const place = textAt(doc, input.at),
      { to } = input
    if (isRefusal(place)) return place
    const stretch = stretchAt(place, input.part),
      making = new Making(doc, context, doc.storyOf(place.id)?.path)
    if (isRefusal(stretch)) return stretch
    if (to !== null && stretch.to <= stretch.from)
      return refuse('invalid', 'There are no words there to make a link of')
    const sought = to === null ? undefined : bookmarkName(to)
    const target = sought === undefined ? undefined : destination(doc, sought)
    if (sought !== undefined && !target) return refuse('invalid', 'Choose an existing bookmark')
    const web = target !== undefined || to === null || /^[a-z][a-z0-9+.-]*:/i.test(to) ? undefined : targetOf(doc, to)
    if (isRefusal(web)) return web
    const { sheet } = doc.formatting,
      styles = new Set(['Hyperlink', 'FollowedHyperlink'].flatMap((name) => sheet.named(name, 'character')?.id ?? []))
    const name = web === undefined ? target?.name : bookmarkOn(making, web.id, wholeOfParagraph(web.element), '_Ref')
    const probe = to === null || name !== undefined ? undefined : making.hyperlink(to, [])
    if (isRefusal(probe)) return probe
    const look = to === null ? undefined : making.standard('Hyperlink')
    for (const { index, from, to: until } of spreadOver(doc, place.paragraphs, stretch)) {
      const p = place.paragraphs[index],
        id = p === undefined ? undefined : idOf(p)
      if (id === undefined || until <= from) continue
      making.change(id, (now) => {
        const linked = relinked(now, from, until, styles, (runs) =>
          to === null
            ? runs
            : [
                element(
                  'w:hyperlink',
                  {
                    ...(name === undefined ? probe?.attributes : { 'w:anchor': name, 'w:history': '1' }),
                    'w:tooltip': input.tip,
                  },
                  runs,
                ),
              ],
        )
        return look === undefined ? linked : restyled(linked, from, until, (e) => put(e, setting('w:rStyle', look)))
      })
    }
    return making.steps([])
  },
  example: { at: 'paragraph 1', to: 'https://example.com/report' },
})
