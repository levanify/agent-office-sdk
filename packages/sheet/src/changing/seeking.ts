export interface Goal { readonly start: number; readonly from: number; readonly to: number; readonly close: number; readonly most: number }
export interface Sought { readonly found: boolean; readonly input: number; readonly gap: number; readonly tries: number }
interface Point { readonly x: number; readonly y: number }

export function seekZero(work: (x: number) => number | undefined, { start, from, to, close, most }: Goal): Sought {
  let tries = 0, best: Point = { x: start, y: Number.POSITIVE_INFINITY }
  const inside = (x: number): number => Math.min(to, Math.max(from, x))
  const look = (x: number): Point | undefined => {
    tries++
    const y = work(x)
    if (y === undefined || !Number.isFinite(y)) return undefined
    const point = { x, y }
    if (Math.abs(y) < Math.abs(best.y)) best = point
    return point
  }
  const done = (): boolean => Math.abs(best.y) <= close || tries >= most
  const end = (): Sought => ({ found: Math.abs(best.y) <= close, input: best.x, gap: best.y, tries })
  const first = look(inside(start))
  if (done()) return end()
  let sides = first === undefined ? undefined : stepped(first, look, inside, done)
  if (done()) return end()
  sides ??= scanned(inside(start), look, { from, to }, done)
  if (sides !== undefined && !done()) narrowed(sides, look, done)
  return end()
}
const opposite = (a: Point, b: Point): boolean => a.y < 0 !== b.y < 0
type Sides = readonly [Point, Point]
type Look = (x: number) => Point | undefined
function stepped(first: Point, look: Look, inside: (x: number) => number, done: () => boolean): Sides | undefined {
  let last = first, step = first.x === 0 ? 0.01 : Math.abs(first.x) * 0.01
  let next = look(inside(first.x + step)) ?? look(inside(first.x - step))
  for (let round = 0; round < 40 && next !== undefined && !done(); round++) {
    if (opposite(last, next)) return [last, next]
    const slope = (next.y - last.y) / (next.x - last.x), wanted = next.x - next.y / slope
    if (!Number.isFinite(wanted) || slope === 0) return undefined
    step = wanted - next.x
    const limit = Math.max(Math.abs(next.x), 1) * 100, at = inside(next.x + Math.sign(step) * Math.min(Math.abs(step), limit))
    if (at === next.x) return undefined
    let then = look(at)
    for (let part = 2; then === undefined && part <= 256 && !done(); part *= 2) then = look(next.x + (at - next.x) / part)
    if (then !== undefined && Math.abs(then.y) > Math.abs(next.y) * 4 && !opposite(then, next)) return undefined
    last = next
    next = then
  }
  return undefined
}
function scanned(start: number, look: Look, { from, to }: Pick<Goal, 'from' | 'to'>, done: () => boolean): Sides | undefined {
  let up = look(start), down = up
  for (let reach = Math.max(Math.abs(start) * 0.1, 0.1); reach < 1e15 && !done(); reach *= 2) {
    const above = start + reach > to ? undefined : look(start + reach), below = start - reach < from ? undefined : look(start - reach)
    if (above !== undefined && up !== undefined && opposite(above, up)) return [up, above]
    if (below !== undefined && down !== undefined && opposite(below, down)) return [down, below]
    up = above ?? up
    down = below ?? down
  }
  const highest = !done() && Number.isFinite(to) ? look(to) : undefined, lowest = !done() && Number.isFinite(from) ? look(from) : undefined
  return highest !== undefined && up !== undefined && opposite(highest, up) ? [up, highest] : lowest !== undefined && down !== undefined && opposite(lowest, down) ? [down, lowest] : undefined
}
function narrowed(sides: Sides, look: Look, done: () => boolean): void {
  let [a, b] = sides, width = Math.abs(b.x - a.x), weightA = 1, weightB = 1
  while (!done()) {
    const straight = (a.x * b.y * weightB - b.x * a.y * weightA) / (b.y * weightB - a.y * weightA), middle = (a.x + b.x) / 2
    const x = straight > Math.min(a.x, b.x) && straight < Math.max(a.x, b.x) ? straight : middle
    if (x === a.x || x === b.x) return
    const point = look(x)
    if (point === undefined) return
    if (opposite(point, a)) { b = point; weightB = 1; weightA /= 2 } else { a = point; weightA = 1; weightB /= 2 }
    const now = Math.abs(b.x - a.x)
    if (now > width / 2 && !done()) {
      const half = look((a.x + b.x) / 2)
      if (half === undefined) return
      if (opposite(half, a)) b = half; else a = half
      weightA = weightB = 1
    }
    width = Math.abs(b.x - a.x)
  }
}
