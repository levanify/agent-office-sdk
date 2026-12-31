import { bytesOfText, strictUtf8 } from '@office/ooxml'
import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { ModelAsset } from './model-view-input.ts'

export const modelColour = (colour: string) =>
  [1, 3, 5].map((start) => Number.parseInt(colour.slice(start, start + 2), 16))
const aligned = (n: number) => 4 * Math.ceil(n / 4)
const generator = 'Agent Office'
const glbHeader = Schema.Struct({
  asset: Schema.Struct({ generator: Schema.Literal(generator), version: Schema.Literal('2.0') }),
  accessors: Schema.Tuple([
    Schema.Struct({ count: Schema.Int.check(Schema.isGreaterThanOrEqualTo(3), Schema.isLessThanOrEqualTo(256)) }),
    Schema.Struct({
      count: Schema.Int.check(
        Schema.isGreaterThanOrEqualTo(3),
        Schema.isLessThanOrEqualTo(768),
        Schema.isMultipleOf(3),
      ),
    }),
  ]),
  materials: Schema.Tuple([
    Schema.Struct({
      pbrMetallicRoughness: Schema.Struct({
        baseColorFactor: Schema.Array(
          Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1)),
        ).check(Schema.isBetweenLength(4, 4)),
      }),
    }),
  ]),
})

export function binaryModel(asset: ModelAsset): Uint8Array {
  const vertices = asset.vertices,
    triangles = asset.triangles
  const indexOffset = 12 * vertices.length,
    indices = triangles.length * 6
  const limit = (pick: (a: number, b: number) => number, first: number) =>
    (['x', 'y', 'z'] as const).map((axis) => vertices.reduce((bound, v) => pick(bound, v[axis]), first))
  const metadata = bytesOfText(
    JSON.stringify({
      asset: { version: '2.0', generator },
      scene: 0,
      scenes: [{ nodes: [0] }],
      nodes: [{ mesh: 0 }],
      meshes: [{ primitives: [{ attributes: { POSITION: 0 }, indices: 1, material: 0 }] }],
      materials: [
        {
          pbrMetallicRoughness: {
            baseColorFactor: [...modelColour(asset.colour).map((c) => c / 255), 1],
            metallicFactor: 0,
            roughnessFactor: 1,
          },
          doubleSided: true,
        },
      ],
      buffers: [{ byteLength: indexOffset + indices }],
      bufferViews: [
        { buffer: 0, byteOffset: 0, byteLength: indexOffset, target: 34962 },
        { buffer: 0, byteOffset: indexOffset, byteLength: indices, target: 34963 },
      ],
      accessors: [
        {
          bufferView: 0,
          componentType: 5126,
          type: 'VEC3',
          count: vertices.length,
          min: limit(Math.min, 1),
          max: limit(Math.max, -1),
        },
        { bufferView: 1, componentType: 5123, type: 'SCALAR', count: triangles.length * 3 },
      ],
    }),
  )
  const end = 20 + aligned(metadata.length),
    length = aligned(indexOffset + indices)
  const bytes = new Uint8Array(end + 8 + length),
    data = new DataView(bytes.buffer)
  data.setUint32(0, 0x46546c67, true)
  data.setUint32(4, 2, true)
  data.setUint32(8, bytes.length, true)
  data.setUint32(12, end - 20, true)
  data.setUint32(16, 0x4e4f534a, true)
  bytes.set(metadata, 20)
  bytes.fill(32, 20 + metadata.length, end)
  data.setUint32(end, length, true)
  data.setUint32(end + 4, 0x004e4942, true)
  let offset = end + 8
  for (const point of vertices)
    for (const n of [point.x, point.y, point.z]) {
      data.setFloat32(offset, n, true)
      offset += 4
    }
  for (const face of triangles)
    for (const n of [face.a, face.b, face.c]) {
      data.setUint16(offset, n, true)
      offset += 2
    }
  return bytes
}
export function embeddedMesh(bytes: Uint8Array): ModelAsset | undefined {
  if (bytes.length < 28 || bytes.length > 32000) return undefined
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.length)
  const end = 20 + data.getUint32(12, true)
  if (end + 8 > bytes.length) return undefined
  const json = strictUtf8(bytes.subarray(20, end))
  if (json === undefined) return undefined
  try {
    const layout = readAs(glbHeader, JSON.parse(json))
    if (Result.isFailure(layout)) return undefined
    const [coordinate, index] = layout.success.accessors
    const start = end + 8,
      first = start + 12 * coordinate.count
    if (first + 2 * index.count > bytes.length) return undefined
    const vertices = Array.from({ length: coordinate.count }, (_, i) => {
      const p = start + 12 * i
      return { x: data.getFloat32(p, true), y: data.getFloat32(p + 4, true), z: data.getFloat32(p + 8, true) }
    })
    const triangles = Array.from({ length: index.count / 3 }, (_, i) => {
      const p = first + 6 * i
      return { a: data.getUint16(p, true), b: data.getUint16(p + 2, true), c: data.getUint16(p + 4, true) }
    })
    const factors = layout.success.materials[0].pbrMetallicRoughness.baseColorFactor
    const colour =
      '#' +
      factors
        .slice(0, 3)
        .map((n) =>
          Math.round(n * 255)
            .toString(16)
            .padStart(2, '0'),
        )
        .join('')
        .toUpperCase()
    const asset = readAs(ModelAsset, { vertices, triangles, colour })
    if (Result.isFailure(asset) || !validFaces(asset.success)) return undefined
    const encoded = binaryModel(asset.success)
    return encoded.length === bytes.length && encoded.every((n, i) => n === bytes[i]) ? asset.success : undefined
  } catch (problem) {
    if (problem instanceof SyntaxError) return undefined
    throw problem
  }
}

type Point = ModelAsset['vertices'][number]
export function normal(a: Point, b: Point, c: Point) {
  const x = b.x - a.x,
    y = b.y - a.y,
    z = b.z - a.z,
    u = c.x - a.x,
    v = c.y - a.y,
    w = c.z - a.z
  const dx = y * w - z * v,
    dy = z * u - x * w,
    dz = x * v - y * u
  return { x: dx, y: dy, z: dz, length: Math.sqrt(dx * dx + dy * dy + dz * dz) }
}
export function validFaces(asset: ModelAsset) {
  return asset.triangles.every((face) => {
    const a = asset.vertices[face.a],
      b = asset.vertices[face.b],
      c = asset.vertices[face.c]
    return a && b && c && normal(a, b, c).length > 0
  })
}
