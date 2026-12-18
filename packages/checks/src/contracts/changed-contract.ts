import { z } from 'zod'
import type { Step } from './planned-changes.ts'
import { Saved, type SavedContract } from './saved-contract.ts'

type Node = Readonly<Record<string, unknown>> | readonly unknown[]
const Branch = z.union([z.array(z.unknown()), z.record(z.string(), z.unknown())])
const word = z.looseObject({ name: z.string().optional(), properties: z.looseObject({ kind: z.looseObject({ const: z.string() }).optional() }).optional() })
function keyIn(node: Node, key: string): string {
  const [field, wanted] = key.split('=')
  if (!Array.isArray(node) || wanted === undefined) return key.replaceAll('~1', '/')
  const at = node.findIndex((item) => { const its = word.parse(item); return (field === 'kind' ? its.properties?.kind?.const : its.name) === wanted })
  if (at < 0) throw new Error(`Nothing is called ${key}`)
  return String(at)
}
const child = (node: Node, key: string): unknown => (Array.isArray(node) ? node[Number(key)] : node[key])
const withChild = (node: Node, key: string, value: unknown): Node => (Array.isArray(node) ? node.with(Number(key), value) : Object.fromEntries([...Object.entries(node).filter(([k]) => k !== key), ...(value === undefined ? [] : [[key, value] as const])]))
function changed(node: unknown, path: readonly string[], step: Step): unknown {
  const here = Branch.parse(node), [first = '', ...rest] = path, key = keyIn(here, first)
  if (rest.length > 0) return withChild(here, key, changed(child(here, key), rest, step))
  const was = child(here, key)
  if ('set' in step) return withChild(here, key, step.set)
  if (was === undefined) throw new Error(`There is nothing at ${step.at}`)
  if ('drop' in step) return withChild(here, key, undefined)
  return 'add' in step ? withChild(here, key, [...z.array(z.unknown()).parse(was), step.add]) : withChild(withChild(here, key, undefined), step.name, was)
}
export const contractWith = (was: SavedContract, steps: readonly Step[]): SavedContract => Saved.parse(steps.reduce<unknown>((now, step) => changed(now, step.at.split('/'), step), was))
