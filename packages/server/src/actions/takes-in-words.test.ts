import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { taking } from '@office/core'
import { takesInWords } from './takes-in-words.ts'

it('T20 T18 preserves limits, options and nesting in compact edit catalogs [cap:ROUTE-FETCH]', () => {
  const edit = {
    name: 'add',
    takes: taking({
      name: Schema.String,
      count: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(512)),
      enabled: Schema.optional(Schema.Boolean),
      cells: Schema.Array(Schema.Union([Schema.String, Schema.Finite])),
      side: Schema.Literals(['left', 'right']),
    }),
  }
  const single = takesInWords([edit]),
    several = takesInWords([edit, { name: 'clear', takes: taking({ confirm: Schema.Boolean }) }])
  expect(single.takes.get('add')).toBe(
    "{ name: string, count: whole number 1..512, enabled?: boolean, cells: (string | number)[], side: 'left' | 'right' }",
  )
  expect(several.takes.get('add')).toBe(
    "{name:text,count:int 1..512,enabled?:bool,cells:(text|number)[],side:'left'|'right'}",
  )
  expect(several.takes.get('clear')).toBe('{confirm:bool}')
})
