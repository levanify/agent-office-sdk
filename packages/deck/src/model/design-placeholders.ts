import { taking, refuse, type Context, type Refusal } from '@office/core'
import {
  child,
  element,
  isElement,
  withAttributes,
  withChild,
  withChildren,
  without,
  type Element,
} from '@office/ooxml'
import { Schema } from 'effect'
import { placeholdersOn } from './design-layouts.ts'
import { isLocked } from './locks.ts'
import { positioned } from './moving.ts'
import { plain, readTransform, transformOf } from './position.ts'
import { mapTree, shapeNumbers } from './shape-tree.ts'
import { At, newName } from './targets.ts'
import { emptyBody } from './text-body.ts'

export const DesignId = Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(4294967295))
const offset = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-100000), Schema.isLessThanOrEqualTo(100000))
const size = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.01), Schema.isLessThanOrEqualTo(100000))
const box = taking({ x: offset, y: offset, width: size, height: size })
export const PlaceholderEdit = Schema.Union([
  taking({ id: DesignId, position: Schema.NullOr(box) }),
  taking({ add: Schema.Literals(['title', 'body', 'obj', 'pic', 'chart', 'tbl', 'subTitle']), position: box }),
  taking({ id: DesignId, shape: At }),
])
export type PlaceholderEdit = typeof PlaceholderEdit.Type

export function designTree(
  tree: Element,
  name: string | undefined,
  edits: readonly PlaceholderEdit[],
  context: Context,
): Element | Refusal<'invalid' | 'not_allowed' | 'unsupported'> {
  const body = child(tree, 'p:cSld')
  if (body === undefined || child(body, 'p:spTree') === undefined)
    return refuse('unsupported', 'The template has no drawing tree')
  const slots = placeholdersOn(tree)
  const used = new Set(slots.map((s) => s.index)),
    nextNumber = shapeNumbers(tree)
  const additions: Element[] = [],
    replacements = new Map<Element, Element>()
  let next = 1
  for (const edit of edits) {
    if ('shape' in edit) return refuse('invalid', 'Use bind to map slide shapes')
    if ('add' in edit) {
      while (used.has(next)) next++
      const number = nextNumber(newName(context))
      const shape = element('p:sp', {}, [
        element('p:nvSpPr', {}, [
          element('p:cNvPr', { id: number, name: 'Placeholder ' + number }),
          element('p:cNvSpPr', {}, [element('a:spLocks', { noGrp: 1 })]),
          element('p:nvPr', {}, [element('p:ph', { idx: next++, type: edit.add })]),
        ]),
        element('p:spPr'),
        emptyBody('p:txBody'),
      ])
      additions.push(positioned(shape, plain(edit.position)))
      continue
    }
    const matches = slots.filter((slot) => slot.id === edit.id),
      shape = matches[0]?.shape
    if (matches.length !== 1 || shape === undefined || replacements.has(shape))
      return refuse('invalid', 'Name each template placeholder once by its drawing ID')
    if (isLocked(shape, 'noMove') || isLocked(shape, 'noResize'))
      return refuse('not_allowed', 'The placeholder is locked')
    if (shape.name !== 'p:sp') return refuse('unsupported', 'Only text and content placeholders can be repositioned')
    if (edit.position === null) {
      const properties = child(shape, 'p:spPr')
      if (properties === undefined || tree.name !== 'p:sldLayout')
        return refuse('invalid', 'Only layout positions can inherit a master position')
      replacements.set(shape, withChild(shape, without(properties, 'a:xfrm'), []))
    } else {
      const old = transformOf(shape)
      replacements.set(
        shape,
        positioned(shape, old === undefined ? plain(edit.position) : { ...readTransform(old), ...edit.position }),
      )
    }
  }
  const labeled = name === undefined ? tree : withChild(tree, withAttributes(body, { name }), [])
  return mapTree(labeled, (root) => {
    const children = root.children.map((node) => (isElement(node) ? (replacements.get(node) ?? node) : node))
    const end = children.findIndex((node) => isElement(node) && node.name === 'p:extLst')
    children.splice(end < 0 ? children.length : end, 0, ...additions)
    return withChildren(root, children)
  })
}
