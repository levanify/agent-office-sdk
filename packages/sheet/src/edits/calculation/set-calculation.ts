import { taking, Amount, defineEdit, placeFrom, record, refuse, UserText } from '@office/core'
import { Schema } from 'effect'
import { amount, without, words } from '../../changing/lasting.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { Calculation, characterSet, currencyRegion, type WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const setCalculation = defineEdit<WorkbookReader, Workbook>()({
  name: 'setCalculation',
  version: 1,
  role: 'editor',
  says: 'Change how the workbook calculates: formulas that go in a circle, the time zone of dates, and when Excel calculates',
  input: taking({
    seed: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(4_294_967_295)).annotate({
        description:
          'Reproduce RAND, RANDBETWEEN and RANDARRAY in this workbook. Excel uses its own random draws when it recalculates',
      }),
    ),
    currencyRegion: Schema.optional(
      currencyRegion.annotate({
        description:
          'Currency input for DOLLAR and VALUE and display for DOLLAR. US uses dollars and GB uses pounds. Excel uses its own regional settings when it recalculates',
      }),
    ),
    characterSet: Schema.optional(
      characterSet.annotate({
        description:
          'The character set for CHAR and CODE in this workspace. The default is windows-1252. Excel uses its own platform setting when it recalculates',
      }),
    ),
    loops: Schema.optional(Schema.Boolean.annotate({ description: 'Whether formulas may go in a circle' })),
    loopCount: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(32_767)).annotate({
        description: 'How often a circle is worked out at most',
      }),
    ),
    loopChange: Schema.optional(
      Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1_000)).annotate({
        description: 'A circle stops when no number moves by more than this',
      }),
    ),
    zone: Schema.optional(
      Schema.String.check(Schema.isMaxLength(60), Schema.isPattern(/^(UTC|[A-Za-z]+(\/[A-Za-z0-9_+-]+)+)$/)).annotate({
        description: 'A time zone, such as Asia/Singapore',
      }),
    ),
    inExcel: Schema.optional(
      Schema.Literals(['auto', 'autoNoTable', 'manual']).annotate({
        description: 'When Excel calculates. Here every result is always kept up to date',
      }),
    ),
  }),
  stored: record({
    currencyRegion: Schema.optional(currencyRegion),
    random: Schema.optional(Amount),
    characterSet: Schema.optional(characterSet),
    loops: Schema.optional(Schema.Boolean),
    loopCount: Schema.optional(Amount),
    loopChange: Schema.optional(Amount),
    zone: Schema.optional(UserText),
    mode: Schema.optional(Schema.Literals(['auto', 'autoNoTable', 'manual'])),
  }),
  refuses: ['nothing_to_change'],
  resolve: (
    _book,
    { seed, loops, loopCount, loopChange, zone, inExcel, currencyRegion: region, characterSet: letters },
  ) => ({
    ...(region === undefined ? {} : { currencyRegion: region }),
    ...(seed === undefined ? {} : { random: amount(seed) }),
    ...(letters === undefined ? {} : { characterSet: letters }),
    ...(loops === undefined ? {} : { loops }),
    ...(loopCount === undefined ? {} : { loopCount: amount(loopCount) }),
    ...(loopChange === undefined ? {} : { loopChange: amount(loopChange) }),
    ...(zone === undefined ? {} : { zone: words(zone) }),
    ...(inExcel === undefined ? {} : { mode: inExcel }),
  }),
  check: (_book, change) =>
    Object.keys(without(change)).length === 0 ? refuse('nothing_to_change', 'Name at least one setting') : undefined,
  touches: () => [{ writes: placeFrom('calculation'), what: 'content' }],
  apply: (book, change) =>
    undoable(book, (to) => {
      to.calculation(Schema.decodeUnknownSync(Calculation)({ ...book.calculation, ...without(change) }))
    }),
  example: { loops: true, loopCount: 100, loopChange: 0.001 },
})
