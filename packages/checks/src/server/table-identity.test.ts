import { expect, it } from 'vitest'
import { withoutChance } from './task-states.ts'

it('C09 compares table identity independent of decimal width and retains distinct references and content [cap:CMD-DECK-INSERT-TABLE-COLUMNS] [cap:CMD-DECK-INSERT-TABLE-ROWS]', () => {
  const part = (column: string, row: string, last: string, width: number) => withoutChance(['ppt/slides/slide1.xml',
    `<a:gridCol w="${width}"><a16:colId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" val="${column}"/></a:gridCol><a16:rowId val="${row}"/><a16:colId val="${last}"/><a:t>3257178</a:t>`])
  const sample = part('3257178', '4', '3257178', 3810000)
  expect(sample).toBe(part('4012345678', '1012345678', '4012345678', 3810000))
  expect(sample).not.toBe(part('4012345678', '1012345678', '3034567890', 3810000))
  expect(sample).not.toBe(part('3257178', '4', '3257178', 3810001))
  expect(sample).toContain('<a:t>3257178</a:t>')
})
