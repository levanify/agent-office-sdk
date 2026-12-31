import { taking, defineEdit, refuse, UserText } from '@office/core'
import { element, isElement, mapElements, withChildren, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { toUnits } from '../../model/ids.ts'
import { layoutsOf } from '../../model/inherit.ts'
import { isLocked } from '../../model/locks.ts'
import { positioned } from '../../model/moving.ts'
import { keptXml } from '../../model/parts.ts'
import { readTransform, transformOf } from '../../model/position.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { kindOf } from '../../model/shapes.ts'
import { idOfShape, mapTree, shapeElements, shownChoice, treeRoot } from '../../model/shape-tree.ts'
import { tableIn } from '../../model/table-ids.ts'
import { resizedTable } from '../../model/table-size.ts'
import { changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

const side = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(72), Schema.isLessThanOrEqualTo(4032)).annotate({
  description: 'Slide dimension in points',
})
const schema = taking({
  width: side,
  height: side,
  orientation: Schema.Literals(['portrait', 'landscape']),
  resizePolicy: Schema.Literals(['fit', 'crop']),
})

export const setSlideSize = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setSlideSize',
  role: 'editor',
  refuses: ['invalid', 'deleted', 'not_allowed', 'unsupported'],
  says: 'Resize deck in points. Fit centers all anchors. Crop fills with overflow. Keep ratios and font sizes.',
  input: schema,
  resolve: (deck, { width, height, orientation, resizePolicy }) => {
    if (orientation === 'portrait' ? width > height : height > width)
      return refuse('invalid', 'The slide dimensions do not match the requested orientation')
    const main = deck.tree(deck.main)
    const before = deck.size
    if (main === undefined || before.width <= 0 || before.height <= 0)
      return refuse('unsupported', 'This presentation has no usable slide size')
    const scale = (resizePolicy === 'fit' ? Math.min : Math.max)(width / before.width, height / before.height)
    const left = (width - before.width * scale) / 2,
      top = (height - before.height * scale) / 2
    const size = element('p:sldSz', { cx: toUnits(width), cy: toUnits(height), type: 'custom' })
    const edits: DeckChange[] = [{ kind: 'presentationPiece', piece: 'p:sldSz', xml: keptXml(size) }]
    const slides = new Map(deck.slides.map((slide) => [String(slide.path), slide.id]))
    const paths = new Set([...slides.keys(), ...layoutsOf(deck).flatMap((layout) => [layout.path, layout.master])])
    for (const path of paths) {
      const tree = deck.tree(path),
        slide = slides.get(path)
      if (tree === undefined) return refuse('deleted', 'A slide or its layout is missing')
      const replacements = new Map<Element, Element>()
      for (const shape of shapeElements(treeRoot(tree))) {
        if (
          kindOf(shownChoice(shape) ?? shape) !== 'chart' &&
          (shape.name === 'mc:AlternateContent' || shape.name === 'p:contentPart')
        )
          return refuse('unsupported', 'A preserved object in this deck cannot be resized')
        if (isLocked(shape, 'noMove') || (scale !== 1 && isLocked(shape, 'noResize')))
          return refuse('not_allowed', 'A locked object prevents changing the slide size')
        const transform = transformOf(shape)
        if (transform === undefined) continue
        const box = readTransform(transform)
        const next = positioned(shape, {
          ...box,
          x: left + box.x * scale,
          y: top + box.y * scale,
          width: box.width * scale,
          height: box.height * scale,
        })
        const table = tableIn(shape)
        if (slide === undefined) {
          replacements.set(
            shape,
            table === undefined || scale === 1
              ? next
              : mapElements(next, (node) => (node.name === 'a:tbl' ? resizedTable(node, scale, scale) : node)),
          )
        } else {
          const id = idOfShape(shape)
          if (id === undefined) return refuse('unsupported', 'An object in this deck has no identity')
          edits.push(pieceChange(slide, id, 'position', transformOf(next)))
          if (table !== undefined && scale !== 1)
            edits.push(pieceChange(slide, id, 'table', resizedTable(table, scale, scale)))
        }
      }
      if (replacements.size > 0) {
        const moved = mapTree(tree, (root) =>
          withChildren(
            root,
            root.children.map((node) => (isElement(node) ? (replacements.get(node) ?? node) : node)),
          ),
        )
        edits.push({ kind: 'partXml', path: readUserText(path), xml: keptXml(moved) })
      }
    }
    return changes(deck, edits)
  },
  example: { width: 540, height: 960, orientation: 'portrait', resizePolicy: 'fit' },
})
