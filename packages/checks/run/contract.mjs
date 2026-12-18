import { readFileSync, writeFileSync, existsSync } from 'node:fs'
import { z } from 'zod'
import { actions } from '../../core/src/public.ts'

const file = new URL('../contract/2026-12-19.json', import.meta.url)
const shape = (schema, io) => z.toJSONSchema(schema, { io, unrepresentable: 'any', reused: 'inline' })
const now = Object.fromEntries(Object.entries(actions).map(([name, a]) => [name, { takes: shape(a.input, 'input'), gives: shape(a.reply, 'output') }]))
const faults = []
const list = (x) => (Array.isArray(x) ? x : [])
function compare(was, is, at, side) {
  if (was === undefined || was === true) return
  if (is === undefined) { faults.push(`${at} is gone`); return }
  const wasAny = list(was.anyOf ?? was.oneOf), isAny = list(is.anyOf ?? is.oneOf)
  if (wasAny.length > 0) {
    if (isAny.length < wasAny.length) faults.push(`${at} accepts or gives fewer kinds than before`)
    if (side === 'gives' && isAny.length > wasAny.length) faults.push(`${at} gives a kind that old callers do not know`)
    for (const [i, part] of wasAny.entries()) if (isAny[i] !== undefined) compare(part, isAny[i], `${at}|${i}`, side)
    return
  }
  if (JSON.stringify(was.type) !== JSON.stringify(is.type)) faults.push(`${at} was ${JSON.stringify(was.type)} and is ${JSON.stringify(is.type)}`)
  const lost = list(was.enum).filter((v) => !list(is.enum).includes(v)), added = list(is.enum).filter((v) => !list(was.enum).includes(v))
  if (side === 'takes' && lost.length > 0) faults.push(`${at} no longer takes ${lost.join(', ')}`)
  if (side === 'gives' && added.length > 0 && was.enum !== undefined) faults.push(`${at} gives new words: ${added.join(', ')}`)
  if (was.const !== is.const) faults.push(`${at} was ${JSON.stringify(was.const)} and is ${JSON.stringify(is.const)}`)
  const required = new Set(list(was.required)), needed = list(is.required).filter((name) => !required.has(name)), dropped = list(was.required).filter((name) => !list(is.required).includes(name))
  if (side === 'takes') for (const name of needed) faults.push(`${at}.${name} must be given now`)
  if (side === 'gives') for (const name of dropped) faults.push(`${at}.${name} may be missing now`)
  for (const [name, part] of Object.entries(was.properties ?? {})) compare(part, is.properties?.[name], `${at}.${name}`, side)
  if (was.items !== undefined) compare(was.items, is.items, `${at}[]`, side)
  for (const limit of ['maxLength', 'maxItems', 'maximum']) if (side === 'takes' && is[limit] !== undefined && (was[limit] === undefined || is[limit] < was[limit])) faults.push(`${at} has a lower ${limit}`)
  for (const limit of ['minLength', 'minItems', 'minimum']) if (side === 'takes' && is[limit] !== undefined && (was[limit] === undefined || is[limit] > was[limit])) faults.push(`${at} has a higher ${limit}`)
  if (side === 'takes' && is.pattern !== was.pattern) faults.push(`${at} has another pattern`)
}
if (process.argv.includes('--publish') && !existsSync(file)) {
  writeFileSync(file, `${JSON.stringify(now, undefined, 1)}\n`)
  console.log('contract: the first version is saved')
} else {
  const was = JSON.parse(readFileSync(file, 'utf8'))
  for (const [name, { takes, gives }] of Object.entries(was)) {
    if (now[name] === undefined) { faults.push(`${name} is gone`); continue }
    compare(takes, now[name].takes, `${name} takes`, 'takes')
    compare(gives, now[name].gives, `${name} gives`, 'gives')
  }
  for (const f of faults) console.log(f)
  console.log(`contract: ${Object.keys(was).length} actions, ${faults.length} changes that would break a caller`)
  process.exitCode = faults.length === 0 ? 0 : 1
}
