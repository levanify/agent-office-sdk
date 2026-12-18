import { hasTwinsAt, unreadable } from './differences.ts'
import { mapOf, own, readShape, walk, type Shape } from './shape.ts'
import type { SavedAction, SavedContract } from './saved-contract.ts'

type Tell = (problem: string) => void
const says = (s: Shape): boolean => Object.keys(s).some((name) => name !== 'description' && name !== 'default')
function ofReply(at: string, reply: Shape, tell: Tell): void {
  if (reply.type?.includes('object') !== true) tell(`${at} is not an object, so nothing can be added to it`)
  walk(reply, at, (s, place) => {
    const known = s.forms === undefined ? undefined : own(s.properties, s.forms.by)?.known, promised = Object.values(s.forms?.forms ?? {}).flat().flatMap((f) => f.replace('?', '').split(/[|/]/))
    if (s.forms !== undefined && (known === undefined || s.required?.includes(s.forms.by) !== true)) tell(`${place}: ${s.forms.by} has to be there, with its known words`)
    for (const word of known ?? []) if (own(s.forms?.forms, word) === undefined) tell(`${place} does not say what comes with "${word}"`)
    for (const field of promised) if (own(s.properties, field) === undefined) tell(`${place} promises "${field}", and has no such field`)
    if (s.forms !== undefined) for (const field of Object.keys(s.properties ?? {})) if (field !== s.forms.by && !promised.includes(field) && s.required?.includes(field) !== true) tell(`${place}.${field} belongs to no kind of reply, so nobody can say who may have it`)
    if (own(s.properties, 'status')?.known !== undefined && s.forms === undefined) tell(`${place} does not say what comes with each status`)
    if (s.additionalProperties === false) tell(`${place} is closed, so a client that saved this description would refuse a new field`)
    if (s.enum !== undefined) tell(`${place} is a fixed list of words, so a client that saved it would refuse a new word`)
  })
  if (Object.values(reply.properties ?? {}).some((s) => s.type?.includes('array') === true && s.maxItems === undefined) && own(reply.properties, 'next') === undefined) tell(`${at} has a list without pages`)
}
function ofInput(at: string, input: Shape, tell: Tell): void {
  walk(input, at, (s, place) => {
    if (s.type?.includes('object') === true && s.additionalProperties !== false && mapOf(s) === undefined && place !== 'edit takes.edits[]') tell(`${place} is open, so a misspelled field would be ignored`)
    if (!says(s)) tell(`${place} says nothing, so no check can see it change`)
  })
  for (const place of hasTwinsAt(input)) tell(`${at}${place} has two forms that nothing tells apart`)
}
function ofAction(name: string, a: SavedAction, tell: Tell): void {
  const input = readShape(a.input), reply = readShape(a.reply), takes = (field: string): boolean => own(input.properties, field) !== undefined, must = (field: string): boolean => input.required?.includes(field) === true, gives = (field: string): boolean => reply.required?.includes(field) === true
  ofReply(`${name} gives`, reply, tell)
  ofInput(`${name} takes`, input, tell)
  if (!takes('request') || !gives('request')) tell(`${name} does not say which request it belongs to`)
  if (!gives('seen')) tell(`${name} does not say what it showed`)
  if (takes('reliedOn') && !(must('request') && must('seen'))) tell(`${name} can save without saying what it was based on`)
  if (a.kind !== 'reads' && !must('changeId')) tell(`${name}: sending it twice would do it twice`)
  if (a.kind === 'needs_person' && own(reply.properties, 'approvalUrl') === undefined) tell(`${name} cannot say that it waits for a person`)
  if (!/^[a-zA-Z0-9_.-]{1,128}$/.test(name)) tell(`${name} is not a name that every MCP client accepts`)
  for (const part of own(input.properties, 'what')?.enum ?? []) if (own(a.roles, String(part)) === undefined) tell(`${name} ${String(part)} does not say who may have it`)
}
export function roomToGrow(contract: SavedContract): readonly string[] {
  const found: string[] = [], tell: Tell = (problem) => { found.push(problem) }, reads = (at: string, written: unknown): boolean => { const problem = unreadable(written); if (problem !== undefined) tell(`${at}${problem}`); return problem === undefined }
  for (const [name, a] of Object.entries(contract.actions)) if (reads(`${name} takes`, a.input) && reads(`${name} gives`, a.reply)) ofAction(name, a, tell)
  for (const [type, edits] of Object.entries(contract.edits)) for (const e of edits) if (reads(`${type} ${e.name}`, e.input)) ofInput(`${type} ${e.name}`, readShape(e.input), tell)
  if (reads('the browser hears', contract.browser.hears)) walk(readShape(contract.browser.hears), 'the browser hears', (s, at) => { if (s.additionalProperties === false && !at.includes('touched[]')) tell(`${at} is closed, so a page from the last release would refuse a new field`) })
  return found
}
