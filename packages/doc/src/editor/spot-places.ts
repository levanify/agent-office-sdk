import type { Spot } from '@office/draw/editor'
import { readBlockId } from '../model/ids.ts'

export const placeOfSpot = ({
  block,
  at,
  endOfLine,
}: Spot): { readonly block: ReturnType<typeof blockOf>; readonly offset: number; readonly endOfLine?: true } => ({
  block: blockOf(block),
  offset: at,
  ...(endOfLine === true ? { endOfLine } : {}),
})
function blockOf(text: string): NonNullable<ReturnType<typeof readBlockId>> {
  const id = readBlockId(text)
  if (id === undefined) throw new Error('A caret stands in a paragraph')
  return id
}
export const starts: ReadonlyMap<string, 'bullet' | { readonly numbers: string }> = new Map<
  string,
  'bullet' | { readonly numbers: string }
>([
  ['- ', 'bullet'],
  ['* ', 'bullet'],
  ['1. ', { numbers: '1.' }],
  ['1) ', { numbers: '1)' }],
  ['a. ', { numbers: 'a.' }],
])
