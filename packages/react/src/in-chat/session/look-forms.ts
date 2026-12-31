import { Effect, Schema } from 'effect'
import { giving, byDefault } from '@office/core'
import { unpackedDrawing } from '../host/unpack.ts'
import type { Look, Old } from '../states/viewing.ts'
import { fromPromise, type Work } from '../../connection/page-runner.ts'

const text = Schema.optional(Schema.String),
  yes = Schema.optional(Schema.Boolean),
  size = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
  line = giving({ name: Schema.String, at: Schema.Finite, size })
const Seen = giving({
  place: Schema.String,
  name: Schema.String,
  width: Schema.Finite.check(Schema.isGreaterThan(0)),
  height: Schema.Finite.check(Schema.isGreaterThan(0)),
  drawing: Schema.String,
  notExact: byDefault(Schema.Array(Schema.String), []),
  about: text,
  turns: giving({ number: Schema.Finite, of: Schema.Finite, before: text, after: text }),
  further: byDefault(giving({ above: text, below: text, left: text, right: text }), {}),
  grid: Schema.optional(
    giving({
      sheet: Schema.String,
      rows: Schema.Array(line),
      columns: Schema.Array(line),
      date1904: Schema.Boolean,
      cells: Schema.Array(
        giving({
          at: Schema.String,
          shown: Schema.String,
          value: Schema.optional(Schema.Union([Schema.String, Schema.Finite, Schema.Boolean, Schema.Null])),
          formula: text,
          format: text,
          quoted: yes,
          across: Schema.optional(Schema.Finite),
          down: Schema.optional(Schema.Finite),
          why: text,
        }),
      ),
    }),
  ),
  spots: byDefault(
    Schema.Array(
      giving({
        id: Schema.String,
        place: Schema.String,
        kind: Schema.String,
        frame: giving({ x: Schema.Finite, y: Schema.Finite, width: size, height: size }),
        text: Schema.String,
        wording: giving({ size, bold: Schema.Boolean, align: Schema.String, anchor: text }),
        linked: yes,
        why: text,
      }),
    ),
    [],
  ),
})
const Stale = giving({ place: Schema.String, state: text })
export const Basis = giving({ request: Schema.String, seen: Schema.String, generation: Schema.String })
export type Basis = typeof Basis.Type
export const LookReply = giving({
  ...Basis.schema.fields,
  id: Schema.String,
  type: Schema.String,
  title: byDefault(Schema.String, ''),
  revision: Schema.Finite,
  mayEdit: byDefault(Schema.Boolean, false),
  view: Schema.optional(Seen),
  notCurrent: byDefault(Schema.Array(Stale), []),
})
export const EditReply = giving({
  ...Basis.schema.fields,
  status: Schema.String,
  change: text,
  approvalUrl: text,
  reviewUrl: text,
})
export const OpenReply = giving({ url: Schema.String, place: text, draft: text })
export const Refused = giving({ error: giving({ refused: Schema.String, message: Schema.String }) })

export const oldIn = ({ notCurrent }: typeof LookReply.Type): readonly Old[] =>
  notCurrent.map(({ place, state }) => ({ place, state }))
export const isAsOld = (one: readonly Old[], other: readonly Old[]): boolean =>
  one.length === other.length &&
  one.every(({ place, state }, i) => place === other[i]?.place && state === other[i].state)
export function lookFrom(reply: typeof LookReply.Type): Work<Look | undefined> {
  const { view, title, type, revision, seen, mayEdit } = reply
  if (view === undefined) return Effect.succeed(undefined)
  const { drawing, ...part } = view
  return Effect.map(
    fromPromise(() => unpackedDrawing(drawing)),
    (picture) => ({
      title,
      type,
      revision,
      seen,
      mayEdit,
      part: { ...part, picture },
      old: oldIn(reply),
    }),
  )
}
