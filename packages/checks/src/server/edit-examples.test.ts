import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import { describe, expect, it } from 'vitest'
import { Option, Result, Schema } from 'effect'
import { giving, readAs } from '@office/core'

const Example = giving({ at: Schema.optional(Schema.String) })
const inSheets = /^[^/]+![A-Z]{1,3}\d+/,
  all = [sheet, deck, doc].flatMap((type) =>
    type.edits.map((edit) => [`${type.name} ${edit.name}`, type.name, edit] as const),
  )

describe('the example that an agent sees for an edit', () => {
  it.each(all)('T02 %s fits what the edit takes, and names a place of this kind of file', (_name, type, edit) => {
    expect(Result.getFailure(readAs(edit.input, edit.example))).toEqual(Option.none())
    const { at } = Schema.decodeUnknownSync(Example)(edit.example)
    if (at !== undefined && type !== 'spreadsheet') expect(at).not.toMatch(inSheets)
  })
})
