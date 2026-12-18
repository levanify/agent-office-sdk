import { z } from 'zod'
import { Failure } from './failure.ts'

const Input = z.looseObject({ properties: z.record(z.string(), z.unknown()).default({}) })
export const Described = z.looseObject({ actions: z.record(z.string(), z.looseObject({ input: Input })), edits: z.record(z.string(), z.array(z.looseObject({ name: z.string() }))).default({}) })
  .transform(({ actions, edits }) => ({
    actions: new Map(Object.entries(actions).map(([name, { input }]) => [name, new Set(Object.keys(input.properties))] as const)),
    edits: new Set(Object.values(edits).flatMap((list) => list.map((e) => e.name))),
  }))
export type Described = z.output<typeof Described>
type Asked = Readonly<Record<string, unknown>>
const onlyShapesTheAnswer: ReadonlySet<string> = new Set(['limit'])
const Edits = z.array(z.looseObject({ edit: z.string() }))
const tooOld = (what: string): Failure => new Failure('old_server', `This server does not know ${what} yet. Ask whoever looks after it to update it. Nothing was changed`)

export function fitted(server: Described, action: string, asked: Asked): Asked | undefined {
  const knows = server.actions.get(action)
  if (knows === undefined) throw tooOld(`"${action}"`)
  const unknown = Object.keys(asked).filter((field) => asked[field] !== undefined && !knows.has(field)), matters = unknown.find((field) => !onlyShapesTheAnswer.has(field))
  if (matters !== undefined) throw tooOld(`"${matters}" in "${action}"`)
  const edits = Edits.safeParse(asked['edits']), strange = edits.data?.find((e) => !server.edits.has(e.edit))
  if (strange !== undefined) throw tooOld(`the edit "${strange.edit}"`)
  return unknown.length === 0 ? undefined : Object.fromEntries(Object.entries(asked).filter(([field]) => knows.has(field)))
}
