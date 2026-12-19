const isPlain = (value: object): boolean => Object.getPrototypeOf(value) === Object.prototype
export function saysTheSame(one: unknown, other: unknown): boolean {
  if (Object.is(one, other)) return true
  if (typeof one !== 'object' || typeof other !== 'object' || one === null || other === null) return false
  if (Array.isArray(one)) return Array.isArray(other) && one.length === other.length && one.every((each, at) => saysTheSame(each, other[at]))
  if (!isPlain(one) || !isPlain(other)) return false
  const left = Object.entries(one), right = new Map<string, unknown>(Object.entries(other))
  return left.length === right.size && left.every(([key, value]) => right.has(key) && saysTheSame(value, right.get(key)))
}
