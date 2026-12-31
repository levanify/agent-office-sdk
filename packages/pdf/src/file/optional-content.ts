import { Schema } from 'effect'
import { isRefusal, type Refusal } from '@office/core'
import { LayerId, type Layer } from '../model/layers.ts'
import { invalid, reference, unsupported, type Dictionary, type ObjectFile, type Value } from './objects.ts'
import { decode, encode } from './pdf-string.ts'
const readLayerId = Schema.decodeUnknownSync(LayerId)

export type Groups = ReadonlyMap<string, Layer>
const direct = (value: Value | undefined): Dictionary | undefined =>
  typeof value === 'object' && value.kind === 'dictionary' ? value.fields : undefined
function refs(value: Value | undefined, known?: ReadonlySet<string>): Set<string> | Refusal {
  if (typeof value !== 'object' || value.kind !== 'array' || value.items.length > 512) return unsupported()
  const result = new Set<string>()
  for (const item of value.items) {
    const ref = reference(item)
    if (ref === undefined) return unsupported()
    if (result.has(ref) || known?.has(ref) === false) return invalid()
    result.add(ref)
  }
  return result
}
function printGroups(value: Value | undefined, all: ReadonlySet<string>): ReadonlySet<string> | Refusal {
  if (value === undefined) return new Set()
  if (typeof value !== 'object' || value.kind !== 'array' || value.items.length !== 1) return unsupported()
  const event = direct(value.items[0]),
    category = event?.get('/Category')
  if (
    event?.get('/Event') !== '/Print' ||
    event.size !== 3 ||
    typeof category !== 'object' ||
    category.kind !== 'array' ||
    category.items.length !== 1 ||
    category.items[0] !== '/Print'
  )
    return unsupported()
  return refs(event.get('/OCGs'), all)
}
export function readGroups(file: ObjectFile): Groups | Refusal {
  const catalog = file.resolve(file.root)
  if (isRefusal(catalog)) return catalog
  const groups = new Map<string, Layer>()
  if (!catalog.fields.has('/OCProperties')) return groups
  const properties = direct(catalog.fields.get('/OCProperties')),
    config = direct(properties?.get('/D'))
  if (
    properties?.size !== 2 ||
    config === undefined ||
    [...config.keys()].some((key) => !['/Order', '/BaseState', '/ON', '/OFF', '/Locked', '/AS'].includes(key))
  )
    return unsupported()
  const all = refs(properties.get('/OCGs'))
  if (isRefusal(all)) return all
  const base = config.get('/BaseState') ?? '/ON'
  if (base !== '/ON' && base !== '/OFF') return unsupported()
  const subset = (key: string) => (config.has(key) ? refs(config.get(key), all) : new Set<string>())
  const on = subset('/ON'),
    off = subset('/OFF'),
    locked = subset('/Locked')
  const order = config.has('/Order') ? subset('/Order') : all,
    print = printGroups(config.get('/AS'), all)
  if (isRefusal(order)) return order
  if (isRefusal(on)) return on
  if (isRefusal(off)) return off
  if (isRefusal(locked)) return locked
  if (isRefusal(print)) return print
  if (all.size === 0 || order.size !== all.size) return unsupported()
  for (const ref of order) {
    if (on.has(ref) && off.has(ref)) return invalid()
    const item = file.resolve(ref)
    if (isRefusal(item)) return item
    const { fields } = item
    if (
      item.stream !== undefined ||
      fields.get('/Type') !== '/OCG' ||
      [...fields.keys()].some((key) => !['/Type', '/Name', '/Usage'].includes(key))
    )
      return unsupported()
    const name = decode(fields.get('/Name'))
    if (name === undefined || !name.isWellFormed() || name.trim() === '' || /\p{Cc}/u.test(name)) return invalid()
    const view = on.has(ref) || (base === '/ON' && !off.has(ref))
    let printed = view
    if (fields.has('/Usage') || print.has(ref)) {
      const usage = direct(fields.get('/Usage')),
        options = direct(usage?.get('/Print')),
        state = options?.get('/PrintState')
      if (!print.has(ref) || usage?.size !== 1 || options?.size !== 1 || (state !== '/ON' && state !== '/OFF'))
        return unsupported()
      printed = state === '/ON'
    }
    const id = readLayerId('g_' + ref.replace(' ', 'g').replace(' ', ''))
    groups.set(ref, { id, name, view, print: printed, locked: locked.has(ref), order: groups.size + 1 })
  }
  return groups
}

export function layerObjects(groups: Groups, layers: readonly Layer[]) {
  const references = new Map([...groups].map(([ref, layer]) => [layer.id, ref]))
  const objects = new Map<string, string>()
  if (layers.length === 0) return { catalog: '', objects }
  for (const layer of layers) {
    const ref = references.get(layer.id)
    if (ref === undefined) throw new Error('Missing layer reference')
    objects.set(
      ref,
      `<< /Type /OCG /Name ${encode(layer.name)} /Usage << /Print << /PrintState /${layer.print ? 'ON' : 'OFF'} >> >> >>`,
    )
  }
  const list = (items: readonly Layer[]) => '[' + items.map((item) => references.get(item.id)).join(' ') + ']'
  const order = list(layers),
    on = list(layers.filter((item) => item.view)),
    off = list(layers.filter((item) => !item.view)),
    locked = list(layers.filter((item) => item.locked))
  const print = `/AS [<< /Event /Print /Category [/Print] /OCGs ${order} >>]`
  return {
    catalog: ` /OCProperties << /OCGs ${order} /D << /BaseState /ON /ON ${on} /OFF ${off} /Order ${order} /Locked ${locked} ${print} >> >>`,
    objects,
  }
}
