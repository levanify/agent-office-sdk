import { defineEdit, refuse, isRefusal, undoWith, type Edit, ownData } from '@office/core'
import {
  arrangementReasons,
  pageProblem,
  arrangeTouches,
  identify,
  stale,
  type ArrangementState,
} from '../../model/page-arrangement.ts'
import { Furniture, FurnitureUpdate, validateTemplate, type FurnitureState } from '../../model/page-furniture.ts'
const readFurnitureUpdate = ownData(FurnitureUpdate)
type State = FurnitureState & ArrangementState
export const pageFurniture: Edit<State, State, 'pageFurniture', typeof Furniture.Type, FurnitureUpdate> = defineEdit<
  State,
  State
>()({
  name: 'pageFurniture',
  role: 'editor',
  version: 1,
  input: Furniture,
  stored: FurnitureUpdate,
  says: 'Add, update or clear running PDF headers, footers and page counters',
  refuses: arrangementReasons,
  example: { pages: 'all', header: 'Operations', footer: 'Page {page} of {pages}', number: { start: 1, padding: 1 } },
  resolve: (state, input, context) => {
    const pages = identify(state, context)
    if (isRefusal(pages)) return pages
    if (state.furniture === undefined) return refuse('unsupported', 'Use an editable source PDF')
    const issue = validateTemplate(
      input,
      pages.map((page) => page.id),
    )
    return (
      issue ??
      readFurnitureUpdate({
        before: state.furniture.template,
        after: input.header === '' && input.footer === '' ? null : input,
      })
    )
  },
  check: ({ furniture }, change) => {
    if (furniture === undefined) return refuse('unsupported', 'Use an editable source PDF')
    if (JSON.stringify(change.before) !== JSON.stringify(furniture.template)) return stale()
    return pageProblem(furniture.check(change))
  },
  touches: arrangeTouches,
  apply: ({ furniture }, change) => {
    furniture?.apply(change)
    return undoWith(pageFurniture, { before: change.after, after: change.before })
  },
})
