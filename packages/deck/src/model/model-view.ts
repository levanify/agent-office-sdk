import { Result } from 'effect'
import { readAs } from '@office/core'
import { at, attribute, child, element, mapElements, withAttributes, writeXml } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import { toUnits } from './ids.ts'
import { embeddedMesh } from './model-asset.ts'
import { Camera, Rotation } from './model-view-input.ts'
import { namespaces, ownId } from './names.ts'
import { stretchedPicture } from './picture.ts'
import { plain, readTransform, transformOf, withPosition, type Box } from './position.ts'
import { readReference, referenceTo, relationTypes } from './relations.ts'
import type { ShapeView } from './shapes.ts'

const modelUri = 'http://schemas.microsoft.com/office/drawing/2017/model3d'
const modelRelation = 'http://schemas.microsoft.com/office/2017/06/relationships/model3d'
const metre = 36000000
const degree = 60000
const units = (n: number) => Math.round(n * degree)
const neutral = { dx: 0, dy: 0, dz: 0 } as const
const one = { n: 1, d: 1 } as const
function cameraOf(camera: Camera) {
  return element('am3d:camera', {}, [
    element('am3d:pos', { x: 0, y: 0, z: Math.round(camera.distance * metre) }),
    element('am3d:up', { dx: 0, dy: metre, dz: 0 }),
    element('am3d:lookAt', { x: 0, y: 0, z: 0 }),
    element('am3d:perspective', { fov: units(camera.fieldOfView) }),
  ])
}
function transform(rotation: Rotation) {
  return element('am3d:trans', {}, [
    element('am3d:meterPerModelUnit', one),
    element('am3d:preTrans', neutral),
    element(
      'am3d:scale',
      {},
      ['sx', 'sy', 'sz'].map((name) => element('am3d:' + name, one)),
    ),
    element('am3d:rot', { ax: units(rotation.x), ay: units(rotation.y), az: units(rotation.z) }),
    element('am3d:postTrans', neutral),
  ])
}
export function savedView(angles: Rotation, camera: Camera) {
  return {
    rotation: { x: units(angles.x) / degree, y: units(angles.y) / degree, z: units(angles.z) / degree },
    camera: { fieldOfView: units(camera.fieldOfView) / degree, distance: Math.round(camera.distance * metre) / metre },
  }
}
interface View {
  readonly camera: Camera
  readonly rotation: Rotation
}
interface ModelFrame extends View {
  readonly id: string
  readonly number: number
  readonly name: string
  readonly position: Box
  readonly glb: string
  readonly png: string
}
export function newModel(view: ModelFrame) {
  const about = element('p:cNvPr', { id: view.number, name: view.name })
  const frame = plain(view.position)
  const placement = [
    withPosition(undefined, 'a:xfrm', frame),
    element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')]),
  ]
  const model = element('am3d:model3d', { 'r:embed': referenceTo(modelRelation, view.glb) }, [
    element('am3d:spPr', {}, placement),
    cameraOf(view.camera),
    transform(view.rotation),
    element('am3d:raster', { rName: 'Agent Office', rVer: '1.0.0' }, [
      element('am3d:blip', { 'r:embed': referenceTo(relationTypes.image, view.png) }),
    ]),
    element('am3d:objViewport', { viewportSz: toUnits(frame.height) }),
    element('am3d:ambientLight', {}, [
      element('am3d:clr', {}, [element('a:srgbClr', { val: 'FFFFFF' })]),
      element('am3d:illuminance', one),
    ]),
  ])
  const native = element('p:graphicFrame', {}, [
    element('p:nvGraphicFramePr', {}, [
      about,
      element('p:cNvGraphicFramePr', {}, [element('a:graphicFrameLocks', { noChangeAspect: true })]),
      element('p:nvPr'),
    ]),
    withPosition(undefined, 'p:xfrm', frame),
    element('a:graphic', {}, [element('a:graphicData', { uri: modelUri }, [model])]),
  ])
  const fallback = element('p:pic', {}, [
    element('p:nvPicPr', {}, [
      about,
      element('p:cNvPicPr', {}, [element('a:picLocks', { noChangeAspect: true, noGrp: true })]),
      element('p:nvPr'),
    ]),
    stretchedPicture('p:blipFill', view.png),
    element('p:spPr', {}, placement),
  ])
  return element('mc:AlternateContent', { [ownId]: view.id, 'xmlns:mc': namespaces.mc, 'xmlns:am3d': modelUri }, [
    element('mc:Choice', { Requires: 'am3d' }, [native]),
    element('mc:Fallback', {}, [fallback]),
  ])
}

function parts(shape: ShapeView) {
  const choice = child(shape.element, 'mc:Choice')
  const model = at(choice, 'p:graphicFrame', 'a:graphic', 'a:graphicData', 'am3d:model3d')
  const raster = child(model, 'am3d:raster')
  const blip = child(raster, 'am3d:blip')
  const picture = at(shape.element, 'mc:Fallback', 'p:pic', 'p:blipFill', 'a:blip')
  return { choice, model, raster, blip, picture, view: child(model, 'am3d:camera'), trans: child(model, 'am3d:trans') }
}

export function modelView(deck: DeckReader, shape: ShapeView) {
  const { choice, model, raster, blip, picture, view, trans } = parts(shape)
  if (
    !model ||
    !view ||
    !trans ||
    !blip ||
    !picture ||
    attribute(choice, 'Requires') !== 'am3d' ||
    attribute(raster, 'rName') !== 'Agent Office' ||
    attribute(raster, 'rVer') !== '1.0.0'
  )
    return undefined
  const data = readReference(attribute(model, 'r:embed'))
  const preview = readReference(attribute(blip, 'r:embed'))
  if (
    !data ||
    data.external ||
    data.type !== modelRelation ||
    !preview ||
    preview.external ||
    preview.type !== relationTypes.image ||
    attribute(picture, 'r:embed') !== attribute(blip, 'r:embed')
  )
    return undefined
  const binary = deck.part(data.target)
  if (
    binary?.type !== 'model/gltf-binary' ||
    binary.content.kind !== 'bytes' ||
    deck.part(preview.target)?.type !== 'image/png'
  )
    return undefined
  const asset = embeddedMesh(binary.content.bytes)
  const angle = child(trans, 'am3d:rot')
  const rotation = readAs(Rotation, {
    x: Number(attribute(angle, 'ax')) / degree,
    y: Number(attribute(angle, 'ay')) / degree,
    z: Number(attribute(angle, 'az')) / degree,
  })
  const camera = readAs(Camera, {
    distance: Number(attribute(child(view, 'am3d:pos'), 'z')) / metre,
    fieldOfView: Number(attribute(child(view, 'am3d:perspective'), 'fov')) / degree,
  })
  if (!asset || Result.isFailure(rotation) || Result.isFailure(camera)) return undefined
  if (
    writeXml(cameraOf(camera.success), false) !== writeXml(view, false) ||
    writeXml(transform(rotation.success), false) !== writeXml(trans, false)
  )
    return undefined
  return { asset, rotation: rotation.success, camera: camera.success, format: 'glb' as const, fallback: 'png' as const }
}
export const modelFrame = (shape: ShapeView) => readTransform(transformOf(shape.shown))
export function revisedModel(shape: ShapeView, camera: Camera, rotation: Rotation, png: string) {
  const { view, trans, blip, picture } = parts(shape)
  return mapElements(shape.element, (item) => {
    if (item === view) return cameraOf(camera)
    if (item === trans) return transform(rotation)
    if (item === blip || item === picture)
      return withAttributes(item, { 'r:embed': referenceTo(relationTypes.image, png) })
    return item
  })
}
