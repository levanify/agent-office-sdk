export function same(a: unknown, b: unknown): boolean {
  if (Object.is(a, b)) return true
  if (typeof a !== 'object' || typeof b !== 'object' || a === null || b === null) return false
  if (Array.isArray(a) !== Array.isArray(b)) return false
  if (Array.isArray(a) && Array.isArray(b)) return a.length === b.length && a.every((x, i) => same(x, b[i]))
  const one = new Map<string, unknown>(Object.entries(a)), two = new Map<string, unknown>(Object.entries(b))
  return [...new Set([...one.keys(), ...two.keys()])].every((key) => same(one.get(key), two.get(key)))
}
export function backIn<T extends object>(now: T, from: T, to: T, read: (value: unknown) => T): T {
  if (same(now, from)) return to
  const here = new Map<string, unknown>(Object.entries(now)), old = new Map<string, unknown>(Object.entries(from)), next = new Map<string, unknown>(Object.entries(to))
  for (const field of new Set([...old.keys(), ...next.keys()])) {
    if (same(old.get(field), next.get(field))) continue
    const value = next.get(field)
    if (value === undefined) here.delete(field); else here.set(field, value)
  }
  return read(Object.fromEntries([...here].filter(([, value]) => value !== undefined)))
}
