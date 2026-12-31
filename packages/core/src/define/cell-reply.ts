import { evaluation } from './expression-steps.ts'
import { Schema } from 'effect'
import { forms, giving, word } from './action.ts'
import { cellCalculation } from './cell-calculation.ts'

export const plain = Schema.Union([Schema.String, Schema.Finite, Schema.Boolean, Schema.Null])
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
  picture: Schema.optional(
    giving({ description: Schema.String }).annotate({ description: 'A picture inside the cell' }),
  ),
  watched: Schema.optional(Schema.Literal(true).annotate({ description: 'Shared worksheet watch on this cell' })),
  structure: Schema.optional(giving({ allowed: Schema.Array(Schema.String), managed: Schema.Boolean })),
  protection: Schema.optional(giving({ allowed: Schema.Array(Schema.String), locked: Schema.Boolean })),
  sparkline: Schema.optional(
    giving({
      kind: word(['line', 'column', 'winLoss']),
      source: Schema.String,
      shared: Schema.Boolean,
      empty: word(['gap', 'zero', 'span']),
      markers: Schema.Boolean,
      axis: Schema.Boolean,
      least: Schema.optional(Schema.Finite),
      most: Schema.optional(Schema.Finite),
      width: Schema.optional(Schema.Finite),
      backwards: Schema.optional(Schema.Boolean),
    }),
  ),
  checkbox: Schema.optional(
    giving({
      checked: Schema.Union([Schema.String, Schema.Finite, Schema.Boolean]),
      unchecked: Schema.Union([Schema.String, Schema.Finite, Schema.Boolean]),
      on: Schema.Boolean,
      state: Schema.optional(word(['checked', 'unchecked', 'blank', 'invalid'])),
    }),
  ),
  runs: Schema.optional(
    Schema.Array(
      giving({
        text: Schema.String,
        font: Schema.optional(
          giving({
            name: Schema.optional(Schema.String),
            size: Schema.optional(Schema.Finite),
            bold: Schema.optional(Schema.Boolean),
            italic: Schema.optional(Schema.Boolean),
            strike: Schema.optional(Schema.Boolean),
            underline: Schema.optional(word(['none', 'single', 'double'])),
            colour: Schema.optional(Schema.String),
            raised: Schema.optional(word(['none', 'superscript', 'subscript'])),
          }),
        ),
      }),
    ),
  ),
  state: word(['empty', 'typed', 'calculated', 'saved', 'may_be_old', 'out_of_date', 'missing']),
  value: Schema.optional(plain),
  shown: Schema.optional(Schema.String),
  lastKnown: Schema.optional(plain),
  asOf: Schema.optional(Schema.String),
  error: Schema.optional(Schema.String),
  formula: Schema.optional(Schema.String),
  savedFrom: Schema.optional(
    Schema.String.annotate({
      description:
        'Whose data this is, such as Bloomberg. It is the last saved value: only Excel with that add-in can refresh it. Say so when you use it',
    }),
  ),
  restsOn: Schema.optional(
    Schema.Array(Schema.String).annotate({
      description: 'This result is worked out from last saved values of these data providers',
    }),
  ),
}).annotate(cellForms())
export const contentCell = giving({
  ...cell.schema.fields,
  rangeAccess: Schema.optional(
    word(['allowed', 'denied']).annotate({
      description:
        'Your permission to edit a cell value in a restricted range. Includes file role, connection and sheet protection. Other edit checks still apply.',
    }),
  ),
}).annotate(cellForms('rangeAccess?'))
export const inspectedCell = giving({
  ...contentCell.schema.fields,
  note: Schema.optional(Schema.String),
  evaluation,
}).annotate(cellForms('rangeAccess?', 'note?', 'evaluation?'))
export type CellReply = typeof inspectedCell.Type
