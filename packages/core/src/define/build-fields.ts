import * as Schema from 'effect/Schema'
import { giving, word } from './action.ts'
const pathPoint = giving({ x: Schema.Finite, y: Schema.Finite })
const clipSettings = {
  durationMs: Schema.Int.check(Schema.isGreaterThan(0)),
  playback: word(['click', 'automatic']),
  startMs: Schema.Natural,
  endMs: Schema.Int.check(Schema.isGreaterThan(0)),
  fadeInMs: Schema.Natural,
  fadeOutMs: Schema.Natural,
  bookmarks: Schema.Array(giving({ name: Schema.String, atMs: Schema.Natural })),
}
export const buildFields = {
  media: Schema.optional(
    Schema.Union([
      giving({ kind: Schema.Literal('audio'), format: Schema.Literal('audio/wav'), ...clipSettings }),
      giving({
        kind: Schema.Literal('video'),
        format: Schema.Literal('video/mp4'),
        poster: word(['image/png', 'image/jpeg']),
        width: Schema.Int.check(Schema.isGreaterThan(0)),
        height: Schema.Int.check(Schema.isGreaterThan(0)),
        ...clipSettings,
      }),
    ]),
  ),
  ink: Schema.optional(Schema.Array(Schema.Array(pathPoint))),
  motionPath: Schema.optional(
    giving({
      trigger: Schema.String,
      durationMs: Schema.Int.check(Schema.isGreaterThan(0)),
      points: Schema.Array(pathPoint),
    }),
  ),
  morph: Schema.optional(
    Schema.Union([
      giving({ from: Schema.String, match: word(['name', 'id']) }),
      giving({ from: Schema.Null, match: Schema.Literal('fade') }),
    ]),
  ),
  builds: Schema.optional(
    Schema.Array(
      giving({
        order: Schema.Int.check(Schema.isGreaterThan(0)),
        phase: word(['entrance', 'emphasis', 'exit']),
        startMs: Schema.Natural,
        durationMs: Schema.Int.check(Schema.isGreaterThan(0)),
        delayMs: Schema.Natural,
      }),
    ),
  ),
  motion: Schema.optional(
    giving({
      offset: Schema.optional(pathPoint),
      atMs: Schema.Natural,
      opacity: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1)),
      scale: Schema.Finite.check(Schema.isGreaterThan(0)),
    }),
  ),
} as const
