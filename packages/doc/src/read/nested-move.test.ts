import { expect, it } from 'vitest'
import { documents } from '../public.ts'
import { done, host } from '../layout/section-widths.cases.ts'

it('W03 refuses a moved subtree crossing the nesting limit and preserves its children at the boundary [cap:CMD-DOCUMENT-MOVE-BLOCKS] [cap:DO-33]', () => {
  const file = documents.create('Subtree', host)
  const grid = { edit: 'addTable', headingRows: 0, totalRow: false } as const
  const place = (level: number) => ({ after: 'table 1 A1 paragraph ' + level })
  done(
    file.edit([
      { ...grid, where: 'end', content: [['Outer']] },
      { ...grid, where: 'end', content: [['Parent']] },
      { ...grid, where: { after: 'table 2 A1 paragraph 1' }, content: [['Child']] },
    ]),
  )
  for (let i = 1; i < 31; i++) done(file.edit([{ ...grid, where: place(i), content: [['Host']] }]))
  const before = done(file.save())
  const move = (level: number) => ({ edit: 'moveBlocks' as const, blocks: ['table 2'], where: place(level) })
  expect(file.edit([move(31)])).toHaveProperty('refused', 'invalid')
  expect(done(file.save())).toEqual(before)
  done(file.edit([move(30)]))
  const copy = done(documents.importOffice(done(file.exportOffice()).bytes, 'Moved.docx', host))
  expect(done(copy.read({ what: 'object', place: 'table 1 A1 paragraph 32' })).objects?.[0]?.text).toBe('Child')
  done(file.undo())
  expect(done(file.save())).toEqual(before)
})
