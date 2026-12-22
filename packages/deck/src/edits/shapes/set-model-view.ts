import { defineEdit, isRefusal, refuse } from '@office/core'
import { placeMedia } from '../../model/carry.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { binaryModel, validFaces } from '../../model/model-asset.ts'
import { modelRaster } from '../../model/model-raster.ts'
import { modelFrame, modelView, newModel, revisedModel, savedView } from '../../model/model-view.ts'
import { ModelViewEdit } from '../../model/model-view-input.ts'
import { keptXml } from '../../model/parts.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { freeName, numberFor, topOf } from '../../model/shape-tree.ts'
import { changes, newShapeId, shapeAtAddress, slideAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const setModelView = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setModelView',
  role: 'editor',
  refuses: ['deleted', 'invalid', 'unsupported'],
  says: 'Place an indexed triangle mesh as an embedded GLB or change its view. Use coordinates from -1 to 1, zero-based triangle indices, XYZ degrees and perspective camera distance in model units. Regenerate the PNG fallback for each view.',
  input: ModelViewEdit,
  example: {
    action: 'create',
    slide: 'Slide 1',
    name: 'Sail',
    position: { x: 60, y: 80, width: 300, height: 300 },
    asset: {
      vertices: [
        { x: 0, y: 1, z: 0 },
        { x: -1, y: -1, z: 0 },
        { x: 1, y: -1, z: 0 },
      ],
      triangles: [{ a: 0, b: 1, c: 2 }],
      colour: '#0077BB',
    },
    rotation: { x: 0, y: 20, z: 0 },
    camera: { distance: 4, fieldOfView: 45 },
  },
  resolve: (deck, input, context) => {
    if (input.action === 'create') {
      const slide = slideAt(deck, input.slide)
      if (isRefusal(slide)) return slide
      const asset = {
        ...input.asset,
        vertices: input.asset.vertices.map((v) => ({ x: Math.fround(v.x), y: Math.fround(v.y), z: Math.fround(v.z) })),
      }
      if (!validFaces(asset))
        return refuse('invalid', 'Use three distinct, noncollinear vertex indices for each triangle')
      const view = savedView(input.rotation, input.camera)
      const image = modelRaster(asset, view.rotation, view.camera, input.position)
      if (!image) return refuse('invalid', 'Keep a visible face and a frame with at most a 4:1 aspect ratio')
      const binary = placeMedia(deck, binaryModel(asset), 'model/gltf-binary', 'glb')
      const preview = placeMedia(deck, image, 'image/png')
      const tree = deck.tree(slide.path),
        id = newShapeId(context)
      const shape = newModel({
        ...view,
        id,
        number: numberFor(id, tree),
        name: input.name ?? freeName(tree, 'Model'),
        position: input.position,
        glb: binary.path,
        png: preview.path,
      })
      return changes(deck, [
        ...binary.changes,
        ...preview.changes,
        { kind: 'addShape', slide: slide.id, after: topOf(tree), xml: keptXml(shape) },
      ])
    }
    if (!input.camera && !input.rotation) return refuse('invalid', 'Give a camera or rotation')
    const found = shapeAtAddress(deck, input.model)
    if (isRefusal(found)) return found
    const { slide, shape } = found
    const current = modelView(deck, shape)
    if (!current) return refuse('unsupported', 'Choose a model created from a supported embedded triangle mesh')
    const { camera, rotation } = savedView(input.rotation ?? current.rotation, input.camera ?? current.camera)
    const image = modelRaster(current.asset, rotation, camera, modelFrame(shape))
    if (!image) return refuse('invalid', 'Choose a view with a visible face')
    const preview = placeMedia(deck, image, 'image/png')
    return changes(deck, [
      ...preview.changes,
      pieceChange(slide.id, shape.id, 'all', revisedModel(shape, camera, rotation, preview.path)),
    ])
  },
})
