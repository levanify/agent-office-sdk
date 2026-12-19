import { sheet } from '@office/sheet'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { z } from 'zod'
import type { SavedContract } from './saved-contract.ts'

const inputs: ReadonlyMap<string, z.ZodType> = new Map([sheet, deck, doc].flatMap((type) => type.edits.map((e) => [`${type.name} ${e.name}`, e.input] as const)))
const Example = z.looseObject({ edit: z.string().optional() })
export const exampleProblems = (was: SavedContract): readonly string[] => Object.entries(was.edits).flatMap(([type, list]) => list.flatMap((e) => {
  const { edit: _edit, ...example } = Example.parse(e.example), error = inputs.get(`${type} ${e.name}`)?.safeParse(example).error
  return error === undefined ? [] : [`BREAKS: ${type} ${e.name} refuses the example that the last release gave: ${error.issues.map((i) => `${i.path.join('.')} ${i.message}`).join(', ')}. It would hurt agents that learned from it. Accept it again`]
}))
