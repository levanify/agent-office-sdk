import { taking, defineEdit, isRefusal, PersonId, placeFrom, refuse } from '@office/core'
import { Schema } from 'effect'
import { RangeAddress } from '../../changing/inputs.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { same } from '../../changing/same.ts'
import { locate } from '../../changing/where.ts'
import { whyNoCells } from '../../changing/writing.ts'
import { readSpot } from '../../model/address.ts'
import { boxIn } from '../../model/boxes.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfArea } from '../../model/place.ts'
import { RangeChange } from '../../model/range-policy.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const rangePolicy = defineEdit<WorkbookReader, Workbook>()({
  name: 'rangePolicy',
  version: 1,
  role: 'owner',
  says: 'Restrict changes to a range or remove an existing rule. Only a workbook owner may manage these rules.',
  input: taking({
    range: RangeAddress,
    grants: Schema.NullOr(Schema.Array(PersonId).check(Schema.isMaxLength(100))).annotate({
      description:
        'Current organization members who may edit this range. Use [] to block all writes and null to remove the rule. File and sheet restrictions still apply.',
    }),
  }),
  stored: RangeChange,
  refuses: ['deleted', 'not_allowed'],
  resolve: (book, { range, grants }, context) => {
    if (context.leaveToServer !== undefined) {
      context.leaveToServer()
      return refuse('not_allowed', 'The server must verify current membership before changing range access')
    }
    const spot = readSpot(range)
    if (spot?.sheet === undefined || spot.whole !== 'cells')
      return refuse('invalid', 'Give one rectangle on a named sheet, such as Revenue!A1:C2')
    if (grants !== null && new Set(grants).size !== grants.length)
      return refuse('invalid', 'Name each permitted member only once')
    const found = locate(book, range)
    if (isRefusal(found)) return found
    return { sheet: found.sheet.id, area: found.area, grants }
  },
  check: (book, { sheet, area, grants }) => {
    const on = book.sheet(sheet)
    if (on === undefined || boxIn(on, area) === undefined) return missing('That range')
    if (grants === null && !on.parts.rangePolicies?.some((rule) => same(rule.area, area)))
      return missing('That range rule')
    if (grants !== null && (grants.length > 100 || new Set(grants).size !== grants.length))
      return refuse('not_allowed', 'Use at most 100 distinct organization members')
    return saysNo(whyNoCells(book, on))
  },
  touches: (_book, { sheet, area }) => [
    { writes: placeFrom(sheet + '/rangePolicies'), what: 'content' },
    { uses: placeOfArea(sheet, area), what: 'existence' },
  ],
  apply: (book, { sheet, area, grants }) =>
    undoable(book, (to) => {
      const current = to.sheet(sheet).parts.rangePolicies ?? []
      const next = current.filter((rule) => !same(rule.area, area))
      if (grants !== null) next.push({ area, grants })
      to.part(sheet, 'rangePolicies', next.length === 0 ? undefined : next)
    }),
  example: { range: 'Revenue!B3:C6', grants: [Schema.decodeUnknownSync(PersonId)('u_2')] },
})
