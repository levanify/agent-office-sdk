import { sheet } from '@office/sheet'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { Result, Schema } from 'effect'
import { giving, issuesIn, readAs } from '@office/core'
import type { SavedContract } from './saved-contract.ts'

const inputs: ReadonlyMap<string, Schema.Codec<unknown, unknown>> = new Map(
  [sheet, deck, doc].flatMap((type) => type.edits.map((e) => [`${type.name} ${e.name}`, e.input] as const)),
)
const Example = giving({ edit: Schema.optional(Schema.String) })
export const exampleProblems = (was: SavedContract): readonly string[] =>
  Object.entries(was.edits).flatMap(([type, list]) =>
    list.flatMap((e) => {
      const { edit: _edit, ...example } = Schema.decodeUnknownSync(Example)(e.example),
        input = inputs.get(`${type} ${e.name}`),
        read = input === undefined ? undefined : readAs(input, example)
      return read === undefined || Result.isSuccess(read)
        ? []
        : [
            `BREAKS: ${type} ${e.name} refuses the example that the last release gave: ${issuesIn(read.failure)
              .map((i) => `${i.path.join('.')} ${i.message}`)
              .join(', ')}. It would hurt agents that learned from it. Accept it again`,
          ]
    }),
  )
