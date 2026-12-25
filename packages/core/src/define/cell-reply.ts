import { evaluation } from './expression-steps.ts'
import { z } from 'zod'
import { forms, giving, word } from './action.ts'
import { cellCalculation } from './cell-calculation.ts'

export const plain = z.union([z.string(), z.number(), z.boolean(), z.null()])
const cellForms = (...extra: string[]) =>
  forms(
    'state',
    {
      empty: [],
      typed: ['value/error', 'runs?', 'picture?'],
      calculated: ['value/error', 'spillBlocker?', 'iteration?'],
      saved: ['value/error', 'spillBlocker?'],
      may_be_old: ['lastKnown'],
      out_of_date: ['lastKnown'],
      missing: [],
    },
    [
      'shown?',
      'asOf?',
      'formula?',
      'savedFrom?',
      'restsOn?',
      'fixedArray?',
      'watched?',
      'checkbox?',
      'sparkline?',
      'structure?',
      'protection?',
      ...extra,
    ],
  )
export const cell = giving({
  ...cellCalculation,
  picture: giving({ description: z.string() }).optional().describe('A picture inside the cell'),
  watched: z.literal(true).optional().describe('Shared worksheet watch on this cell'),
  structure: giving({ allowed: z.array(z.string()), managed: z.boolean() }).optional(),
  protection: giving({ allowed: z.array(z.string()), locked: z.boolean() }).optional(),
  sparkline: giving({
    kind: word(['line', 'column', 'winLoss']),
    source: z.string(),
    shared: z.boolean(),
    empty: word(['gap', 'zero', 'span']),
    markers: z.boolean(),
    axis: z.boolean(),
    least: z.number().optional(),
    most: z.number().optional(),
    width: z.number().optional(),
    backwards: z.boolean().optional(),
  }).optional(),
  checkbox: giving({
    checked: z.union([z.string(), z.number(), z.boolean()]),
    unchecked: z.union([z.string(), z.number(), z.boolean()]),
    on: z.boolean(),
    state: word(['checked', 'unchecked', 'blank', 'invalid']).optional(),
  }).optional(),
  runs: z
    .array(
      giving({
        text: z.string(),
        font: giving({
          name: z.string().optional(),
          size: z.number().optional(),
          bold: z.boolean().optional(),
          italic: z.boolean().optional(),
          strike: z.boolean().optional(),
          underline: word(['none', 'single', 'double']).optional(),
          colour: z.string().optional(),
          raised: word(['none', 'superscript', 'subscript']).optional(),
        }).optional(),
      }),
    )
    .optional(),
  state: word(['empty', 'typed', 'calculated', 'saved', 'may_be_old', 'out_of_date', 'missing']),
  value: plain.optional(),
  shown: z.string().optional(),
  lastKnown: plain.optional(),
  asOf: z.string().optional(),
  error: z.string().optional(),
  formula: z.string().optional(),
  savedFrom: z
    .string()
    .optional()
    .describe(
      'Whose data this is, such as Bloomberg. It is the last saved value: only Excel with that add-in can refresh it. Say so when you use it',
    ),
  restsOn: z
    .array(z.string())
    .optional()
    .describe('This result is worked out from last saved values of these data providers'),
}).meta(cellForms())
export const contentCell = cell
  .extend({
    rangeAccess: word(['allowed', 'denied'])
      .optional()
      .describe(
        'Your permission to edit a cell value in a restricted range. Includes file role, connection and sheet protection. Other edit checks still apply.',
      ),
  })
  .meta(cellForms('rangeAccess?'))
export const inspectedCell = contentCell
  .extend({ note: z.string().optional(), evaluation })
  .meta(cellForms('rangeAccess?', 'note?', 'evaluation?'))
export type CellReply = z.infer<typeof inspectedCell>
