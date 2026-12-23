import {
  contoursOf,
  crossings,
  cross,
  edges,
  inside,
  keyOf,
  minus,
  same,
  twiceArea,
  type Contour,
  type Edge,
  type Ring,
  type Vertex,
} from './path-contours.ts'
export type Combination = 'union' | 'subtract' | 'intersect' | 'combine' | 'fragment'
type Region = readonly Contour[]
interface Atom extends Edge {
  readonly positive: number
  readonly negative: number
}
function divided(regions: readonly Region[]) {
  const pieces = regions.flatMap((region, index) =>
    region.flatMap((ring) =>
      edges(ring.vertices).map((edge) => ({
        edge,
        bit: 1 << index,
        points: new Map([
          [keyOf(edge.from), edge.from],
          [keyOf(edge.to), edge.to],
        ]),
      })),
    ),
  )
  if (pieces.length > 256) return undefined
  let cuts = 0
  for (const [index, a] of pieces.entries())
    for (const b of pieces.slice(index + 1)) {
      if (a.bit === b.bit) continue
      for (const p of crossings(a.edge, b.edge)) {
        if (++cuts > 2048) return undefined
        a.points.set(keyOf(p), p)
        b.points.set(keyOf(p), p)
      }
    }
  const atoms = new Map<string, Atom>()
  for (const { edge, bit, points } of pieces) {
    const direction = minus(edge.to, edge.from)
    const ordered = [...points.values()].sort((a, b) => (a.x - b.x) * direction.x + (a.y - b.y) * direction.y)
    for (const [i, p] of ordered.entries()) {
      const q = ordered[i + 1]
      if (!q) continue
      const forward = keyOf(p) < keyOf(q)
      const from = forward ? p : q,
        to = forward ? q : p,
        key = keyOf(from) + '/' + keyOf(to)
      const old = atoms.get(key)
      atoms.set(key, {
        from,
        to,
        positive: (old?.positive ?? 0) + (forward ? bit : 0),
        negative: (old?.negative ?? 0) + (forward ? 0 : bit),
      })
    }
  }
  return atoms.values()
}
function bucket(operation: Combination, mask: number, all: number) {
  switch (operation) {
    case 'fragment':
      return mask
    case 'union':
      return mask === 0 ? 0 : 1
    case 'intersect':
      return mask === all ? 1 : 0
    case 'subtract':
      return mask === 1 ? 1 : 0
    case 'combine':
      return mask.toString(2).replaceAll('0', '').length % 2
  }
}
function boundaries(regions: readonly Region[], operation: Combination) {
  const atoms = divided(regions)
  if (!atoms) return undefined
  const buckets = new Map<number, Edge[]>()
  function add(id: number, from: Vertex, to: Vertex) {
    if (id === 0) return
    const list = buckets.get(id) ?? []
    list.push({ from, to })
    buckets.set(id, list)
  }
  for (const { from, to, positive, negative } of atoms) {
    const mid = { x: (from.x + to.x) / 2, y: (from.y + to.y) / 2 }
    let covering = 0
    for (const [index, region] of regions.entries()) {
      const bit = 1 << index
      if ((bit & (positive | negative)) !== 0) continue
      if (region.filter((ring) => inside(ring.vertices, mid)).length % 2 === 1) covering += bit
    }
    const all = (1 << regions.length) - 1
    const a = bucket(operation, positive + covering, all),
      b = bucket(operation, negative + covering, all)
    if (a === b) continue
    add(a, from, to)
    add(b, to, from)
  }
  return buckets
}
function simplified(ring: Ring) {
  return ring.filter((p, i) => {
    const a = ring[(i + ring.length - 1) % ring.length],
      b = ring[(i + 1) % ring.length]
    return a && b && Math.abs(cross(minus(p, a), minus(b, p))) > 1e-8
  })
}
function traced(list: readonly Edge[]) {
  const unused = new Set(list),
    rings: Ring[] = []
  const outgoing = new Map<string, Edge[]>()
  for (const edge of list) {
    const key = keyOf(edge.from),
      choices = outgoing.get(key) ?? []
    choices.push(edge)
    outgoing.set(key, choices)
  }
  function following(edge: Edge) {
    const from = minus(edge.from, edge.to)
    function clockwise(a: Edge, b: Edge) {
      const one = minus(a.to, edge.to),
        two = minus(b.to, edge.to)
      const side = Math.sign(cross(from, one)) - Math.sign(cross(from, two))
      return side === 0 ? cross(one, two) : side
    }
    return outgoing
      .get(keyOf(edge.to))
      ?.filter((candidate) => unused.has(candidate))
      .sort(clockwise)[0]
  }
  for (const first of list) {
    if (!unused.delete(first)) continue
    const ring = [first.from]
    let current = first
    while (!same(current.to, first.from)) {
      ring.push(current.to)
      const next = following(current)
      if (!next) return undefined
      unused.delete(next)
      current = next
    }
    rings.push(simplified(ring))
  }
  return contoursOf(rings)
}
function separate(outline: Region): readonly Region[] {
  const islands = outline.filter((contour) => !contour.hole)
  const groups = new Map(islands.map((island) => [island, [island]]))
  for (const ring of outline) {
    const [point] = ring.vertices
    if (!ring.hole || !point) continue
    const owner = islands
      .filter((outer) => inside(outer.vertices, point))
      .sort((a, b) => twiceArea(a.vertices) - twiceArea(b.vertices))[0]
    if (owner) groups.get(owner)?.push(ring)
  }
  return [...groups.values()]
}
export function combined(regions: readonly Region[], operation: Combination): readonly Region[] | undefined {
  const buckets = boundaries(regions, operation)
  if (!buckets || buckets.size === 0) return undefined
  const result: Region[] = []
  for (const list of buckets.values()) {
    const contours = traced(list)
    if (!contours) return undefined
    if (operation === 'fragment') result.push(...separate(contours))
    else result.push(contours)
  }
  return result
}
