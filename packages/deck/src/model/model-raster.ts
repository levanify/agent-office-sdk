import { cosine, sine, tangent, type Frame } from '@office/draw'
import { bytesOfText, deflated } from '@office/ooxml'
import { modelColour, normal } from './model-asset.ts'
import type { ModelAsset, Camera, Rotation } from './model-view-input.ts'

function png(rows: Uint8Array, width: number, height: number): Uint8Array {
  const body = deflated(rows)
  const result = new Uint8Array(57 + body.length),
    data = new DataView(result.buffer)
  result.set([137, 80, 78, 71, 13, 10, 26, 10])
  const head = new Uint8Array(13),
    header = new DataView(head.buffer)
  header.setUint32(0, width)
  header.setUint32(4, height)
  head.set([8, 6], 8)
  let offset = 8
  function chunk(type: string, bytes: Uint8Array) {
    data.setUint32(offset, bytes.length)
    result.set(bytesOfText(type), offset + 4)
    result.set(bytes, offset + 8)
    const end = offset + 8 + bytes.length
    let crc = 0xffffffff
    for (let i = offset + 4; i < end; i++) {
      crc ^= data.getUint8(i)
      for (let bit = 0; bit < 8; bit++) crc = (crc & 1) === 0 ? crc >>> 1 : (crc >>> 1) ^ 0xedb88320
    }
    data.setUint32(end, crc ^ 0xffffffff)
    offset = end + 4
  }
  chunk('IHDR', head)
  chunk('IDAT', body)
  chunk('IEND', new Uint8Array())
  return result
}
const turn = (u: number, v: number, a: number) => [u * cosine(a) - v * sine(a), u * sine(a) + v * cosine(a)] as const
function rotate(v: Rotation, angle: Rotation) {
  const [y, z] = turn(v.y, v.z, angle.x)
  const [depth, x] = turn(z, v.x, angle.y)
  const [across, up] = turn(x, y, angle.z)
  return { x: across, y: up, z: depth }
}
function edge(a: Rotation, b: Rotation, x: number, y: number) {
  return (b.x - a.x) * (y - a.y) - (b.y - a.y) * (x - a.x)
}
export function modelRaster(
  asset: ModelAsset,
  rotation: Rotation,
  camera: Camera,
  frame: Frame,
): Uint8Array | undefined {
  const ratio = frame.width / frame.height
  if (!(ratio >= 0.25 && ratio <= 4)) return undefined
  const width = Math.round(Math.min(256, 256 * ratio)),
    height = Math.round(Math.min(256, 256 / ratio))
  const scale = height / (2 * tangent(camera.fieldOfView / 2))
  const points = asset.vertices.map((point) => {
    const p = rotate(point, rotation)
    const z = 1 / (camera.distance - p.z)
    return { x: width / 2 + p.x * scale * z, y: height / 2 - p.y * scale * z, z, p }
  })
  const depth = new Float64Array(width * height),
    stride = 4 * width + 1
  const rows = new Uint8Array(stride * height),
    rgb = modelColour(asset.colour)
  let visible = false
  for (const face of asset.triangles) {
    const a = points[face.a],
      b = points[face.b],
      c = points[face.c]
    if (!a || !b || !c) return undefined
    const area = edge(a, b, c.x, c.y)
    if (area === 0) continue
    const n = normal(a.p, b.p, c.p)
    const shade = 0.35 + (0.65 * Math.abs(n.z)) / n.length
    const fill = rgb.map((channel) => Math.round(channel * shade))
    const left = Math.max(0, Math.floor(Math.min(a.x, b.x, c.x))),
      right = Math.min(width, Math.ceil(Math.max(a.x, b.x, c.x)))
    const top = Math.max(0, Math.floor(Math.min(a.y, b.y, c.y))),
      bottom = Math.min(height, Math.ceil(Math.max(a.y, b.y, c.y)))
    for (let y = top; y < bottom; y++)
      for (let x = left; x < right; x++) {
        const u = edge(b, c, x + 0.5, y + 0.5) / area,
          v = edge(c, a, x + 0.5, y + 0.5) / area,
          w = edge(a, b, x + 0.5, y + 0.5) / area
        if (u < 0 || v < 0 || w < 0) continue
        const distance = u * a.z + v * b.z + w * c.z
        const index = y * width + x
        if (distance <= (depth[index] ?? 0)) continue
        depth[index] = distance
        const offset = y * stride + 1 + x * 4
        rows.set(fill, offset)
        rows[offset + 3] = 255
        visible = true
      }
  }
  return visible ? png(rows, width, height) : undefined
}
