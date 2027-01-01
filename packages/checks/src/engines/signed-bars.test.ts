import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import {
  OfficePackage,
  checkPackage,
  attribute,
  child,
  childrenOf,
  elementsOf,
  textOf,
  withChildren,
} from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { Schema } from 'effect'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
const bar = Schema.Struct({
  bar: Schema.Struct({ from: Schema.Finite, to: Schema.Finite, axis: Schema.optional(Schema.Finite) }),
})
it('S14 pairs newly authored data bars with native signed limits and preserves imported legacy behavior [cap:SH-17] [cap:CMD-SPREADSHEET-SET-CONDITIONAL-FORMATS]', () => {
  const context = shelfContext(),
    host = { context: () => context },
    book = workbooks.create('Bars', host)
  const path = 'xl/worksheets/sheet1.xml'
  const get = (current: typeof book, address: string) => {
    const item = accepted(current.objects('Sheet1!@formats:' + address)).objects[0]
    return Schema.decodeUnknownSync(bar)(JSON.parse(item?.text ?? '{}')).bar
  }
  try {
    accepted(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values: [[-8], [0], [24]] },
        { edit: 'setConditionalFormats', range: 'Sheet1!A1:A3', rules: [{ when: 'bar', colour: '#113355' }] },
      ]),
    )
    const bytes = accepted(book.exportOffice()).bytes,
      pack = OfficePackage.open(bytes)
    expect(checkPackage(pack)).toEqual([])
    const tree = pack.xml(path)
    if (tree === undefined) throw Error('Missing worksheet')
    const old = child(child(tree, 'conditionalFormatting'), 'cfRule')
    const link = child(child(child(old, 'extLst'), 'ext'), 'x14:id')
    expect(link).toBeDefined()
    if (link === undefined) throw Error('Missing bar identifier')
    const modern = childrenOf(child(tree, 'extLst'), 'ext').flatMap((ext) =>
      childrenOf(child(ext, 'x14:conditionalFormattings'), 'x14:conditionalFormatting'),
    )
    const companion = child(modern[0], 'x14:cfRule')
    expect(modern).toHaveLength(1)
    expect(attribute(companion, 'id')).toEqual(textOf(link))
    expect(textOf(child(modern[0], 'xm:sqref'))).toBe('A1:A3')
    expect(child(companion, 'x14:dataBar')).toBeDefined()
    const copy = accepted(workbooks.importOffice(bytes, 'Signed.xlsx', host))
    try {
      for (const current of [book, copy]) {
        expect(get(current, 'A1')).toEqual({ axis: 0.25, from: 0, to: 0.25 })
        expect(get(current, 'A3')).toEqual({ axis: 0.25, from: 0.25, to: 1 })
        accepted(current.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[-24]] }]))
        expect(get(current, 'A1')).toEqual({ axis: 0.5, from: 0, to: 0.5 })
        accepted(current.undo())
        expect(get(current, 'A1')).toEqual({ axis: 0.25, from: 0, to: 0.25 })
      }
    } finally {
      copy.dispose()
    }
    const legacy = elementsOf(tree)
      .filter((node) => node.name !== 'extLst')
      .map((node) =>
        node.name !== 'conditionalFormatting'
          ? node
          : withChildren(
              node,
              elementsOf(node).map((rule) =>
                withChildren(
                  rule,
                  elementsOf(rule).filter((x) => x.name !== 'extLst'),
                ),
              ),
            ),
      )
    pack.setXml(path, withChildren(tree, legacy))
    const plain = accepted(workbooks.importOffice(pack.save(1), 'Legacy.xlsx', host))
    try {
      expect(get(plain, 'A1')).toEqual({ from: 0, to: 0.1 })
      expect(OfficePackage.open(accepted(plain.exportOffice()).bytes).text(path)).not.toContain('x14:dataBar')
    } finally {
      plain.dispose()
    }
  } finally {
    book.dispose()
  }
})
