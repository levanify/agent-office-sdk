import { actions } from '@office/core'
import { sheet } from '@office/sheet'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
const loose = (name: string, value: unknown, seen = new Set<unknown>(), found: string[] = []): string[] => {
  if (typeof value !== 'object' && typeof value !== 'function' || value === null || seen.has(value)) return found
  seen.add(value)
  if (value instanceof RegExp || ArrayBuffer.isView(value)) return found
  if ('_zod' in value) { const shape = (value as { _zod: { def: { shape?: object } } })._zod.def.shape; if (shape !== undefined && !Object.isFrozen(shape)) found.push(`${name} shape`); return found }
  if (!Object.isFrozen(value) && typeof value !== 'function') found.push(name)
  for (const key of Reflect.ownKeys(value)) { const d = Object.getOwnPropertyDescriptor(value, key); if (d && 'value' in d) loose(`${name}.${String(key)}`, d.value, seen, found) }
  return found
}
const out = [...loose('actions', actions), ...loose('sheet', sheet), ...loose('deck', deck), ...loose('doc', doc)]
console.log(out.length); console.log([...new Set(out.map((x) => x.replace(/\d+/g, 'N')))].slice(0, 60).join('\n'))
