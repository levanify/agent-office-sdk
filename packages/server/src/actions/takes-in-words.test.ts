import { expect, it } from 'vitest'
import { z } from 'zod'
import { takesInWords } from './takes-in-words.ts'

it('T20 T18 preserves limits, options and nesting in compact edit catalogs [cap:ROUTE-FETCH]', () => {
  const edit = { name: 'add', takes: z.strictObject({
    name: z.string(), count: z.int().min(1).max(512), enabled: z.boolean().optional(),
    cells: z.array(z.union([z.string(), z.number()])), side: z.enum(['left', 'right']),
  }) }
  const single = takesInWords([edit]), several = takesInWords([edit, { name: 'clear', takes: z.strictObject({ confirm: z.boolean() }) }])
  expect(single.takes.get('add')).toBe("{ name: string, count: whole number 1..512, enabled?: boolean, cells: (string | number)[], side: 'left' | 'right' }")
  expect(several.takes.get('add')).toBe("{name:text,count:int 1..512,enabled?:bool,cells:(text|number)[],side:'left'|'right'}")
  expect(several.takes.get('clear')).toBe('{confirm:bool}')
})
