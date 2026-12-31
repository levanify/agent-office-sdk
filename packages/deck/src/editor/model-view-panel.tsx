import { Result } from 'effect'
import { readAs } from '@office/core'
import { useState, type ReactNode } from 'react'
import { Amount, Part, Press, usePart } from '@office/draw/editor'
import { ModelAsset } from '../model/model-view-input.ts'
import type { Open } from './panel-fields.tsx'
import { setModelView } from './raw-edits.ts'

const sample = () =>
  JSON.stringify({
    vertices: [
      { x: 0, y: 1, z: 0 },
      { x: -1, y: -1, z: 0.7 },
      { x: 1, y: -1, z: 0.7 },
      { x: 0, y: -1, z: -1 },
    ],
    triangles: [
      { a: 0, b: 1, c: 2 },
      { a: 0, b: 2, c: 3 },
      { a: 0, b: 3, c: 1 },
      { a: 1, b: 3, c: 2 },
    ],
    colour: '#197FA8',
  })
function meshFrom(text: string) {
  try {
    return Result.getOrUndefined(readAs(ModelAsset, JSON.parse(text)))
  } catch (problem) {
    if (problem instanceof SyntaxError) return undefined
    throw problem
  }
}
export function InsertModelView({ view }: Open): ReactNode {
  const off = usePart(
    view.followers,
    'state',
    () => !view.canEdit || !view.can('setModelView') || view.choice.slides.length !== 1,
  )
  const [mesh, setMesh] = useState(sample)
  const [error, showError] = useState(false)
  if (!view.page) return null
  function insert() {
    const asset = meshFrom(mesh)
    if (!asset) {
      showError(true)
      return
    }
    const { width, height } = view.deck.size,
      side = Math.min(4096, Math.min(width, height) * 0.6)
    const position = { x: (width - side) / 2, y: (height - side) / 2, width: side, height: side }
    const edit = setModelView({
      action: 'create',
      slide: view.choice.slide,
      asset,
      position,
      rotation: { x: 10, y: 15, z: 0 },
      camera: { distance: 4, fieldOfView: 45 },
    })
    view.editNew([edit], 'Insert 3D model')
  }
  return (
    <Part title="3D model">
      <div className="ao-writing">
        <label>
          Mesh JSON
          <textarea
            className="ao-input"
            aria-label="Mesh JSON"
            value={mesh}
            disabled={off}
            rows={4}
            maxLength={64000}
            spellCheck={false}
            onChange={(event) => {
              setMesh(event.currentTarget.value)
              showError(false)
            }}
          />
        </label>
        {error ? (
          <p role="alert">
            Use 3–256 vertices from −1 to 1, 1–256 triangles with indices starting at 0, and a colour like #197FA8.
          </p>
        ) : null}
      </div>
      <Press says="Insert 3D model" look="plain" icon="plus" off={off} onPress={insert} />
    </Part>
  )
}
export function ModelViewPanel({ view }: Open): ReactNode {
  const state = usePart(view.followers, 'state', () => view.facts.shape?.model3d)
  const off = usePart(view.followers, 'state', () => !view.canEdit || !view.can('setModelView'))
  const [model] = view.addresses
  if (!state || model === undefined) return null
  const { camera, rotation, asset } = state
  return (
    <Part title="3D view">
      <p className="ao-empty">{asset.triangles.length} triangles · GLB with PNG preview</p>
      {(['x', 'y', 'z'] as const).map((axis) => (
        <Amount
          key={axis}
          says={'Rotate ' + axis.toUpperCase()}
          unit="°"
          off={off}
          value={rotation[axis]}
          least={-360}
          most={360}
          onDone={(value) => {
            view.edit(
              [setModelView({ action: 'view', model, rotation: { ...rotation, [axis]: value } })],
              'Rotate 3D model',
            )
          }}
        />
      ))}
      <Amount
        says="Camera distance"
        value={camera.distance}
        off={off}
        least={3}
        most={12}
        onDone={(distance) => {
          view.edit(
            [setModelView({ action: 'view', model, camera: { ...camera, distance } })],
            'Change camera distance',
          )
        }}
      />
      <Amount
        says="Field of view"
        value={camera.fieldOfView}
        unit="°"
        off={off}
        least={15}
        most={90}
        onDone={(fieldOfView) => {
          view.edit(
            [setModelView({ action: 'view', model, camera: { ...camera, fieldOfView } })],
            'Change field of view',
          )
        }}
      />
    </Part>
  )
}
