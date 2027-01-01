import * as Schema from 'effect/Schema'
import { listOf } from './ids.ts'
import { oneBy } from './one-by.ts'
import { giving, taking, word } from './action.ts'
import { id, version } from './fields.ts'

const slide = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200))
export const screen = taking({
  slide,
  next: Schema.optional(slide),
  previous: Schema.optional(slide),
  black: Schema.Boolean,
  playback: Schema.optional(Schema.Literals(['playing', 'looping', 'paused', 'stopped'])),
})
const coordinate = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1))
export const audienceMark = oneBy('action', [
  taking({ action: Schema.Literal('erase') }),
  taking({
    action: Schema.Literal('laser'),
    x: coordinate,
    y: coordinate,
    ttl: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(100), Schema.isLessThanOrEqualTo(10_000))),
  }),
  taking({
    action: Schema.Literal('ink'),
    points: listOf(taking({ x: coordinate, y: coordinate })).check(Schema.isMinLength(2), Schema.isMaxLength(256)),
  }),
])
export type AudienceMark = typeof audienceMark.Type
export const presentationControl = Schema.Union([
  audienceMark,
  taking({ action: Schema.Literals(['play', 'pause', 'loop', 'next', 'previous', 'black', 'show', 'exit']) }),
  taking({ action: Schema.Literal('jump'), slide }),
])
export const presentation = {
  session: id,
  sequence: version,
  expires: Schema.String,
  status: word(['active', 'waiting', 'closed', 'rejected']),
  screen: giving({
    slide,
    next: Schema.optional(slide),
    previous: Schema.optional(slide),
    black: Schema.Boolean,
    playback: Schema.optional(word(['playing', 'looping', 'paused', 'stopped'])),
  }),
  pending: Schema.optional(
    giving({
      action: word([
        'play',
        'pause',
        'loop',
        'next',
        'previous',
        'black',
        'show',
        'exit',
        'jump',
        'laser',
        'ink',
        'erase',
      ]),
      slide: Schema.optional(slide),
      x: Schema.optional(Schema.Finite),
      y: Schema.optional(Schema.Finite),
      ttl: Schema.optional(Schema.Int),
      points: Schema.optional(Schema.Array(giving({ x: Schema.Finite, y: Schema.Finite }))),
    }),
  ),
} as const
export const presentationStates = { active: [], waiting: ['pending'], closed: [], rejected: [] } as const
export const showFields = ['session', 'sequence', 'expires', 'screen'] as const
