import { defineFunction } from '../../values/define-function.ts'
import { tableQuery } from '../../values/table-query.ts'

export const query = defineFunction({
  name: 'QUERY', takes: ['array', 'text', 'number??'], gives: 'block', errors: 'swallowed',
  calculate: (_, source, expression, headers = 0) => tableQuery(source, expression, headers),
})
