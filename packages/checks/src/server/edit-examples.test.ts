import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import { describe, expect, it } from 'vitest'
import { z } from 'zod'

const Example = z.looseObject({ at: z.string().optional() })
const inSheets = /^[^/]+![A-Z]{1,3}\d+/, all = [sheet, deck, doc].flatMap((type) => type.edits.map((edit) => [`${type.name} ${edit.name}`, type.name, edit] as const))

describe('the example that an agent sees for an edit', () => {
  it.each(all)('T02 %s fits what the edit takes, and names a place of this kind of file', (_name, type, edit) => {
    expect(edit.input.safeParse(edit.example).error).toBeUndefined()
    const { at } = Example.parse(edit.example)
    if (at !== undefined && type !== 'spreadsheet') expect(at).not.toMatch(inSheets)
  })
})
