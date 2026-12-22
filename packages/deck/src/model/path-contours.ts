export interface Vertex {
  readonly x: number
  readonly y: number
}
export type Ring = readonly Vertex[]
export interface Contour {
  readonly hole: boolean
  readonly vertices: Ring
}
export interface Edge {
  readonly from: Vertex
  readonly to: Vertex
}
const snapped = (n: number) => Math.round(n * 1000) / 1000
export const vertex = (x: number, y: number): Vertex => ({ x: snapped(x), y: snapped(y) })
export const same = (a: Vertex, b: Vertex) => a.x === b.x && a.y === b.y
export const minus = (a: Vertex, b: Vertex): Vertex => ({ x: a.x - b.x, y: a.y - b.y })
export const cross = (a: Vertex, b: Vertex) => a.x * b.y - a.y * b.x
const scale = (p: Vertex) => ({ x: Math.round(p.x * 1000), y: Math.round(p.y * 1000) })
export const keyOf = (p: Vertex) => p.x + ',' + p.y
export function edges(vertices: Ring): readonly Edge[] {
  return vertices.flatMap((from, index) => {
    const to = vertices[(index + 1) % vertices.length]
    return to === undefined ? [] : [{ from, to }]
  })
}
export const twiceArea = (vertices: Ring) => edges(vertices).reduce((area, edge) => area + cross(edge.from, edge.to), 0)
function bounds(p: Vertex, edge: Edge) {
  return (
    p.x >= Math.min(edge.from.x, edge.to.x) &&
    p.x <= Math.max(edge.from.x, edge.to.x) &&
    p.y >= Math.min(edge.from.y, edge.to.y) &&
    p.y <= Math.max(edge.from.y, edge.to.y)
  )
}
export function crossings(first: Edge, second: Edge): Ring {
  const a = scale(first.from),
    b = scale(first.to),
    c = scale(second.from),
    d = scale(second.to)
  const r = minus(b, a),
    s = minus(d, c),
    ca = minus(c, a)
  const denom = cross(r, s)
  if (denom === 0) {
    if (cross(ca, r) !== 0) return []
    return [
      ...new Map(
        [first.from, first.to, second.from, second.to]
          .filter((p) => bounds(p, first) && bounds(p, second))
          .map((p) => [keyOf(p), p]),
      ).values(),
    ]
  }
  const t = cross(ca, s) / denom,
    u = cross(ca, r) / denom
  if (t < 0 || t > 1 || u < 0 || u > 1) return []
  if (t === 0) return [first.from]
  if (t === 1) return [first.to]
  if (u === 0) return [second.from]
  if (u === 1) return [second.to]
  const rounded = (value: number) => Math.round(value * 100000) / 100000000
  return [{ x: rounded(a.x + t * r.x), y: rounded(a.y + t * r.y) }]
}
export function inside(ring: Ring, point: Vertex) {
  let result = false
  for (const [i, a] of ring.entries()) {
    const b = ring[(i + 1) % ring.length]
    if (!b || a.y > point.y === b.y > point.y) continue
    if (a.x + ((point.y - a.y) * (b.x - a.x)) / (b.y - a.y) > point.x) result = !result
  }
  return result
}
const endpoint = (edge: Edge, point: Vertex) => same(edge.from, point) || same(edge.to, point)
export function contoursOf(rings: readonly Ring[]): readonly Contour[] | undefined {
  const count = rings.reduce((n, r) => n + r.length, 0)
  if (count === 0 || count > 256 || rings.some((r) => r.length < 3)) return undefined
  const loops = rings.map((ring) => ring.map((p) => vertex(p.x, p.y)))
  const seen: Edge[] = []
  for (const ring of loops) {
    if (new Set(ring.map(keyOf)).size !== ring.length || Math.abs(twiceArea(ring)) < 0.000001) return undefined
    for (const edge of edges(ring)) {
      const { x, y } = edge.from
      if (!Number.isFinite(x) || !Number.isFinite(y) || Math.abs(x) > 100000 || Math.abs(y) > 100000) return undefined
      for (const prior of seen) {
        const hits = crossings(edge, prior)
        const [hit] = hits
        if (!hit) continue
        if (hits.length > 1 || !endpoint(edge, hit) || !endpoint(prior, hit)) return undefined
      }
      seen.push(edge)
    }
  }
  return loops.map((vertices) => {
    const [a, b] = vertices
    if (!a || !b) throw new Error('An outline needs an edge')
    const midpoint = { x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 }
    const hole = loops.filter((other) => other !== vertices && inside(other, midpoint)).length % 2 === 1
    const reversed = twiceArea(vertices) < 0 !== hole
    return { hole, vertices: reversed ? [a, ...vertices.slice(1).reverse()] : vertices }
  })
}
