import { defineEdit, isRefusal, refuse } from '@office/core'
import { child } from '@office/ooxml'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { diagramDrawing } from '../../model/diagram-drawing.ts'
import { diagramData, diagramLayout } from '../../model/diagram-model.ts'
import { addDiagram, diagramParts } from '../../model/diagram-parts.ts'
import { DiagramEdit, orderedDiagram, revisedDiagram } from '../../model/diagram-tree.ts'
import { keptXml } from '../../model/parts.ts'
import { plain, readTransform, transformOf } from '../../model/position.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { changes, newShapeId, path, shapeAtAddress, slideAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const setDiagram = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setDiagram',
  role: 'editor',
  refuses: ['deleted', 'invalid', 'unsupported'],
  says: 'Creates a hierarchy, edits its labels, adds, moves, promotes, demotes or removes a subtree, or changes its layout. Use stable node IDs and zero-based sibling indices.',
  input: DiagramEdit,
  resolve: (deck, input, context) => {
    if (input.action === 'create') {
      const slide = slideAt(deck, input.slide)
      if (isRefusal(slide)) return slide
      const tree = orderedDiagram(input.layout, input.nodes)
      if (!tree || input.position.width === 0 || input.position.height === 0)
        return refuse('invalid', 'Give a nonempty hierarchy with unique IDs, valid parents and a positive frame')
      const added = addDiagram(deck, slide, newShapeId(context), input.name, plain(input.position), tree)
      return added === undefined
        ? refuse('invalid', 'That diagram name is already in use by a part')
        : changes(deck, added)
    }
    const target = shapeAtAddress(deck, input.diagram)
    if (isRefusal(target)) return target
    const { slide, shape } = target
    const model = diagramParts(deck, slide, shape.shown)
    if (!model) return refuse('unsupported', 'Choose an editable hierarchy')
    const tree = revisedDiagram(model.tree, input)
    if (!tree)
      return refuse(
        'invalid',
        'Choose an existing item, a valid parent outside its subtree and a sibling index in range. Keep at least one root.',
      )
    const position = readTransform(transformOf(shape.shown))
    return changes(deck, [
      pieceChange(slide.id, shape.id, 'about', child(shape.shown, 'p:nvGraphicFramePr')),
      { kind: 'partXml', path: path(model.data), xml: keptXml(diagramData(tree, model.relation)) },
      { kind: 'partXml', path: path(model.drawing), xml: keptXml(diagramDrawing(tree, position)) },
      ...(tree.layout === model.tree.layout
        ? []
        : [{ kind: 'partXml' as const, path: path(model.layout), xml: keptXml(diagramLayout(tree.layout)) }]),
    ])
  },
  example: {
    action: 'create',
    slide: 'Slide 1',
    name: 'Team',
    layout: 'down',
    position: { x: 80, y: 100, width: 800, height: 360 },
    nodes: [
      { id: 1, parent: null, text: 'Team' },
      { id: 2, parent: 1, text: 'Operations' },
    ],
  },
})
