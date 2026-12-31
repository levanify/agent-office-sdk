import { Result, Schema } from 'effect'
import { giving, byDefault, turnedInto, readAs } from '@office/core'
import { Failure } from './failure.ts'

const Input = giving({ properties: byDefault(Schema.Record(Schema.String, Schema.Unknown), {}) })
export const Described = turnedInto(
  giving({
    actions: Schema.Record(Schema.String, giving({ input: Input })),
    edits: byDefault(Schema.Record(Schema.String, Schema.Array(giving({ name: Schema.String }))), {}),
  }),
  ({ actions, edits }) => ({
    actions: new Map(
      Object.entries(actions).map(([name, { input }]) => [name, new Set(Object.keys(input.properties))] as const),
    ),
    edits: new Set(Object.values(edits).flatMap((list) => list.map((e) => e.name))),
  }),
)
export type Described = typeof Described.Type
type Asked = Readonly<Record<string, unknown>>
const onlyShapesTheAnswer: ReadonlySet<string> = new Set(['limit'])
const Edits = Schema.Array(giving({ edit: Schema.String }))
const tooOld = (what: string): Failure =>
  new Failure({
    reason: 'old_server',
    message: `This server does not know ${what} yet. Ask whoever looks after it to update it. Nothing was changed`,
  })

export function fitted(server: Described, action: string, asked: Asked): Result.Result<Asked | undefined, Failure> {
  const knows = server.actions.get(action)
  if (knows === undefined) return Result.fail(tooOld(`"${action}"`))
  const unknown = Object.keys(asked).filter((field) => asked[field] !== undefined && !knows.has(field)),
    matters = unknown.find((field) => !onlyShapesTheAnswer.has(field))
  if (matters !== undefined) return Result.fail(tooOld(`"${matters}" in "${action}"`))
  const edits = readAs(Edits, asked['edits']),
    strange = Result.getOrUndefined(edits)?.find((e) => !server.edits.has(e.edit))
  if (strange !== undefined) return Result.fail(tooOld(`the edit "${strange.edit}"`))
  return Result.succeed(
    unknown.length === 0 ? undefined : Object.fromEntries(Object.entries(asked).filter(([field]) => knows.has(field))),
  )
}
