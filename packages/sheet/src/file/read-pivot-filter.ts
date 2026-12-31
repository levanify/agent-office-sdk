import { Schema } from 'effect'
import { Amount, UserText } from '@office/core'
import { attribute, child, childrenOf, elementsOf, numberAt, type Element } from '@office/ooxml'
import type { Table } from '../model/sheet-parts.ts'
import type { Pivot } from '../model/pivot-parts.ts'
import { readEscaped } from './escaped-text.ts'

type Member = NonNullable<Pivot['filter']>['members'][number]
function memberOf(item: Element | undefined): Member | undefined {
  const text = attribute(item, 'v') ?? '',
    kind = item?.name
  if (kind === 'm') return null
  if (kind === 'n') return Schema.decodeUnknownSync(Amount)(Number(text))
  if (kind === 'b') return text === '1'
  return kind === 's' ? Schema.decodeUnknownSync(UserText)(readEscaped(text)) : undefined
}
export function filterRead(
  cached: readonly Element[],
  shown: readonly Element[],
  columns: Table['columns'],
): Pivot['filter'] {
  for (const [index, field] of shown.entries()) {
    const items = childrenOf(child(field, 'items'), 'item'),
      column = columns[index]?.column
    if (column === undefined || !items.some((item) => attribute(item, 'h') === '1')) continue
    const shared = child(cached[index], 'sharedItems'),
      known = shared === undefined ? [] : [...elementsOf(shared)],
      members = items.flatMap((item) => {
        const at = attribute(item, 'h') === '1' ? undefined : numberAt(item, 'x'),
          member = at === undefined ? undefined : memberOf(known[at])
        return member === undefined ? [] : [member]
      })
    return members.length === 0 ? undefined : { column, members }
  }
  return undefined
}
