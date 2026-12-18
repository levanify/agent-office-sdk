import { defineEdit, isRefusal, placeFrom, record, refuse } from '@office/core'
import { LinkInput, linkFrom, linkReasons, newLink } from '../../changing/linking.ts'
import { noPlace } from '../../changing/margin-asks.ts'
import { Link, type HasMargin, type WritesMargin } from '../../model/margin.ts'
import { marginUndo } from './put-margin-back.ts'

export const linkTo = defineEdit<HasMargin, WritesMargin>()({
  name: 'linkTo', version: 1, role: 'editor', says: 'Show a number of another file, and keep the connection to it',
  input: LinkInput,
  stored: record({ link: Link }),
  refuses: linkReasons,
  resolve: (file, { at, ...asked }, context) => {
    const anchor = file.anchorFor(at)
    if (anchor === undefined) return noPlace(at)
    if (file.textAt?.(anchor) === undefined) return refuse('unsupported', `${at} cannot show a linked number. Name a piece of text, such as a paragraph or a cell of a table`)
    const link = linkFrom(context, { ...asked, id: file.margin.links.find((l) => l.at === anchor)?.id ?? newLink(context.ids), at: anchor })
    return isRefusal(link) ? link : { link }
  },
  check: (file, { link }) => (file.addressOf(link.at) === undefined ? refuse('deleted', 'That place is not there any more. Read the file again') : undefined),
  touches: (_file, { link }) => [{ writes: placeFrom(link.at), what: 'content' }],
  apply: (file, { link }) => marginUndo(file, { links: [{ id: link.id, to: link }], texts: [{ at: link.at, text: link.shown }] }),
  example: { at: 'Revenue!C12', artifact: 'a_1', address: 'Model!C12' },
})
