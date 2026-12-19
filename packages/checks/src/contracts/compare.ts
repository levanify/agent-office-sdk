import { roles, type Role } from '@office/core'
import { hurts, instead, type Fault, type Level, type Part } from './advice.ts'
import { componentsBroken } from './components.ts'
import { cannotRead, givesDifferently, takesDifferently, type Difference } from './differences.ts'
import { own } from './shape.ts'
import type { SavedAction, SavedContract, SavedEdit, SavedStep } from './saved-contract.ts'

export interface Change { readonly level: Level; readonly part: Part; readonly place: string; readonly fault: Fault; readonly why: string }
type Tell = (place: string, fault: Fault, why: string, level?: Level) => void
const rank = (role: Role): number => roles.indexOf(role)
const all = (list: readonly Difference[], at: string, tell: Tell): void => { for (const d of list) tell(`${at}${d.place}`, d.fault, d.why, d.level) }

function role(was: Role, is: Role | undefined, at: string, tell: Tell): void {
  if (is === undefined) tell(at, 'role', 'does not say any more who may do it')
  else if (rank(is) > rank(was)) tell(at, 'role', `needs the role ${is}, and needed ${was}`)
  else if (rank(is) < rank(was)) tell(at, 'more', `a ${is} can do this now, and it needed ${was}`, 'needs approval')
}
function ofAction(name: string, was: SavedAction, is: SavedAction | undefined, tell: Tell): void {
  if (is === undefined) { tell(name, 'gone', 'was removed or renamed'); return }
  if (was.kind !== is.kind) tell(name, 'acts', `was "${was.kind}" and is now "${is.kind}"`)
  role(was.role, is.role, name, tell)
  for (const [part, needed] of Object.entries(was.roles ?? {})) role(needed, own(is.roles, part), `${name} ${part}`, tell)
  if (was.does !== is.does) tell(name, 'wording', 'is described with other words', 'test with agents')
  if (was.order !== is.order) tell(name, 'order', `the order was "${was.order ?? ''}" and is now "${is.order ?? ''}"`)
  for (const word of was.errors) if (!is.errors.includes(word)) tell(name, 'words', `never answers "${word}" any more`)
  all(takesDifferently(was.input, is.input), `${name} takes`, tell)
  all(givesDifferently(was.reply, is.reply), `${name} gives`, tell)
}
function ofEdit(type: string, was: SavedEdit, is: SavedEdit | undefined, tell: Tell): void {
  const at = `${type} ${was.name}`
  if (is === undefined) { tell(at, 'gone', 'was removed or renamed'); return }
  role(was.role, is.role, at, tell)
  if (was.does !== is.does) tell(at, 'wording', 'is described with other words', 'test with agents')
  for (const word of was.refuses) if (!is.refuses.includes(word)) tell(at, 'words', `never answers "${word}" any more`)
  all(takesDifferently(was.input, is.input), at, tell)
}
function ofStep(type: string, name: string, was: SavedStep, is: SavedStep | undefined, tell: Tell): void {
  const at = `${type} ${name}`
  if (is === undefined) { tell(at, 'record', 'cannot be read any more'); return }
  const still = was.version === is.version ? is.stored : own(is.older ?? {}, String(was.version))
  if (still === undefined) { tell(at, 'record', `was recorded as version ${was.version}, and only ${[...Object.keys(is.older ?? {}), is.version].join(', ')} can be read`); return }
  for (const version of Object.keys(was.older ?? {})) if (own(is.older ?? {}, version) === undefined) tell(at, 'record', `does not read version ${version} any more`)
  for (const d of cannotRead(was.stored, still)) tell(`${at}${d.place}`, d.fault === 'unclear' ? 'unclear' : 'record', d.why)
  for (const d of cannotRead(is.stored, was.stored)) tell(`${at}${d.place}`, 'back', `the last release cannot read this: ${d.why}`, 'needs approval')
}

export function compare(was: SavedContract, is: SavedContract): readonly Change[] {
  const found: Change[] = [], about = (part: Part): Tell => (place, fault, why, level = 'breaks') => { found.push({ level, part, place, fault, why }) }
  const actions = about('actions'), edits = about('edits'), recorded = about('recorded')
  for (const [name, action] of Object.entries(was.actions)) ofAction(name, action, own(is.actions, name), actions)
  for (const name of Object.keys(is.actions)) if (own(was.actions, name) === undefined) actions(name, 'wording', 'is new', 'test with agents')
  for (const [type, list] of Object.entries(was.edits)) for (const edit of list) ofEdit(type, edit, own(is.edits, type)?.find((e) => e.name === edit.name), edits)
  for (const word of was.refusals) if (!is.refusals.includes(word)) about('refusals')(word, 'words', 'is never answered any more')
  for (const version of was.speaks) if (!is.speaks.includes(version)) about('versions')(version, 'gone', 'is not spoken any more')
  for (const address of was.addresses) if (!is.addresses.includes(address)) about('addresses')(address, 'gone', 'does not answer any more')
  all(takesDifferently(was.browser.sends, is.browser.sends), 'the browser sends', about('browser'))
  all(givesDifferently(was.browser.hears, is.browser.hears), 'the browser hears', about('browser'))
  for (const [type, steps] of Object.entries(was.recorded)) for (const [name, step] of Object.entries(steps)) ofStep(type, name, step, own(own(is.recorded, type), name), recorded)
  for (const why of componentsBroken(was.components, is.components)) about('components')('', 'gone', why)
  const once = new Map(found.map((c) => [JSON.stringify(c), c]))
  return [...once.values()]
}
export const inWords = (c: Change): string => `${c.level === 'breaks' ? 'BREAKS' : c.level}: ${c.place === '' ? '' : `${c.place} `}${c.why}. It would hurt ${hurts[c.part]}. ${instead[c.fault]}`
