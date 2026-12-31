import { Amount, defineEdit, placeFrom, placeOf, refuse, undoWith, type Edit } from '@office/core'
import { Schema } from 'effect'
import { pageId } from '../../model/outline.ts'
import { Insertion, PageUpdate, type PageState } from '../../model/page-insertion.ts'

export const insertPage: Edit<PageState, PageState, 'insertPage', typeof Insertion.Type, PageUpdate> = defineEdit<
  PageState,
  PageState
>()({
  name: 'insertPage',
  role: 'editor',
  version: 1,
  input: Insertion,
  stored: PageUpdate,
  says: 'Insert a blank PDF page after a stable page reference or before the first page while preserving existing destinations',
  refuses: ['invalid', 'deleted', 'changed_since', 'unsupported'],
  resolve: ({ pageOrder }, { after, size, rotation }, context) => {
    if (pageOrder === undefined) {
      context.leaveToServer?.()
      return refuse('invalid', 'Insert a page on the server with the original PDF')
    }
    return {
      id: pageOrder.next,
      after: after === null ? null : pageId(after),
      width: Schema.decodeUnknownSync(Amount)(size.width),
      height: Schema.decodeUnknownSync(Amount)(size.height),
      rotation: Schema.decodeUnknownSync(Amount)(rotation),
      append: true,
    }
  },
  check: ({ pageOrder }, change) => {
    if (pageOrder === undefined || (change.after !== null && !pageOrder.targets.includes(change.after)))
      return refuse('deleted', 'That page is unavailable')
    if (change.append === pageOrder.targets.includes(change.id))
      return refuse('changed_since', 'The page order has changed')
    if (!pageOrder.supports(change)) {
      if (change.append && change.id !== pageOrder.next) return refuse('changed_since', 'The page order has changed')
      return refuse('unsupported', 'This PDF cannot safely change its page tree')
    }
    return undefined
  },
  touches: (_, { id, after }) => [
    { writes: placeFrom('pdfPages'), what: 'content' },
    { writes: placeOf(id), what: 'existence' },
    ...(after === null ? [] : [{ uses: placeOf(after), what: 'existence' as const }]),
  ],
  apply: ({ pageOrder }, change) => {
    pageOrder?.apply(change)
    return undoWith(insertPage, { ...change, append: !change.append })
  },
  example: { after: '3 0 R', size: { width: 612, height: 792 }, rotation: 0 },
})
