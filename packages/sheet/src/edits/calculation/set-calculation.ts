import { Amount, defineEdit, placeFrom, record, refuse, UserText } from '@office/core'
import { z } from 'zod'
import { amount, without, words } from '../../changing/lasting.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { Calculation, characterSet, currencyRegion, type WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const setCalculation = defineEdit<WorkbookReader, Workbook>()({
  name: 'setCalculation',
  version: 1,
  role: 'editor',
  says: 'Change how the workbook calculates: formulas that go in a circle, the time zone of dates, and when Excel calculates',
  input: z.strictObject({
    seed: z
      .int()
      .min(0)
      .max(4_294_967_295)
      .optional()
      .describe(
        'Reproduce RAND, RANDBETWEEN and RANDARRAY in this workbook. Excel uses its own random draws when it recalculates',
      ),
    currencyRegion: currencyRegion
      .optional()
      .describe(
        'Currency input for DOLLAR and VALUE and display for DOLLAR. US uses dollars and GB uses pounds. Excel uses its own regional settings when it recalculates',
      ),
    characterSet: characterSet
      .optional()
      .describe(
        'The character set for CHAR and CODE in this workspace. The default is windows-1252. Excel uses its own platform setting when it recalculates',
      ),
    loops: z.boolean().optional().describe('Whether formulas may go in a circle'),
    loopCount: z.int().min(1).max(32_767).optional().describe('How often a circle is worked out at most'),
    loopChange: z
      .number()
      .min(0)
      .max(1_000)
      .optional()
      .describe('A circle stops when no number moves by more than this'),
    zone: z
      .string()
      .max(60)
      .regex(/^(UTC|[A-Za-z]+(\/[A-Za-z0-9_+-]+)+)$/)
      .optional()
      .describe('A time zone, such as Asia/Singapore'),
    inExcel: z
      .enum(['auto', 'autoNoTable', 'manual'])
      .optional()
      .describe('When Excel calculates. Here every result is always kept up to date'),
  }),
  stored: record({
    currencyRegion: currencyRegion.optional(),
    random: Amount.optional(),
    characterSet: characterSet.optional(),
    loops: z.boolean().optional(),
    loopCount: Amount.optional(),
    loopChange: Amount.optional(),
    zone: UserText.optional(),
    mode: z.enum(['auto', 'autoNoTable', 'manual']).optional(),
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
      to.calculation(Calculation.parse({ ...book.calculation, ...without(change) }))
    }),
  example: { loops: true, loopCount: 100, loopChange: 0.001 },
})
