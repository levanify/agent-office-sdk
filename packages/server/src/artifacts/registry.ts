import type { Served } from './open-file.ts'

export type Registry = ReadonlyMap<string, Served>
export function registryOf(types: readonly Served[]): Registry {
  const registry = new Map<string, Served>()
  for (const type of types) {
    if (registry.has(type.name)) throw new TypeError(`Two providers are registered for ${type.name}`)
    registry.set(type.name, type)
  }
  return registry
}
export function typeIn(types: Registry, name: string): Served {
  const type = types.get(name)
  if (type === undefined) throw new Error(`Nobody has joined the type ${name} to this server`)
  return type
}
