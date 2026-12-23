import { isRefusal, refuse, type EditPrincipal, type ProposedChange, type Refusal } from '@office/core'
import { child, childrenOf, elementsOf, element, mapElements, type Element } from '@office/ooxml'
import { z } from 'zod'
import type { DocReader } from './doc.ts'
import { SlotKey, PartPath, type BlockId } from './ids.ts'
import type { Making } from './making.ts'
import { keptXml, Steps } from './steps.ts'
import { paragraphAt } from './targets.ts'
import { drop, isOn, put, setting, valueOf } from './tree.ts'
import { choiceOf, withChoice, type WordChoice } from './word-choices.ts'

export const Binding = z.string().regex(/^[A-Za-z][A-Za-z0-9_]{0,31}$/)
const tagPrefix = 'ao-form:'
const lock = 'w:documentProtection'
const settings = (doc: DocReader) => childrenOf(doc.tree(doc.related('settings') ?? ''), lock)
interface Field {
  readonly block: BlockId
  readonly binding: string
  readonly choice: WordChoice
}
interface Form {
  readonly mode: 'forms' | 'unsupported'
  readonly fields: readonly Field[]
}
const choiceTag = (p: Element) => valueOf(child(child(p, 'w:sdt'), 'w:sdtPr'), 'w:tag')
function compatible(fields: readonly Field[]) {
  const known = new Map<string, string>()
  for (const { binding, choice } of fields) {
    const signature = JSON.stringify([choice.selected, choice.options.map((item) => item.value).toSorted()])
    if (known.has(binding) && known.get(binding) !== signature) return false
    known.set(binding, signature)
  }
  return true
}
export function restrictedForm(doc: DocReader): Form | undefined {
  const protections = settings(doc)
  const active = protections.find((e) => isOn(e.attributes['w:enforcement'] ?? '0'))
  if (!active) return
  const foreign = { mode: 'unsupported', fields: [] } as const
  if (
    protections.length !== 1 ||
    active.attributes['w:edit'] !== 'forms' ||
    elementsOf(active).length > 0 ||
    Object.keys(active.attributes).some((k) => k !== 'w:edit' && k !== 'w:enforcement')
  )
    return foreign
  const fields: Field[] = []
  for (const b of doc.blocks) {
    if (b.kind !== 'paragraph') continue
    const tag = choiceTag(b.element)
    if (!tag?.startsWith(tagPrefix)) continue
    const choice = choiceOf(b.element),
      binding = Binding.safeParse(tag.slice(tagPrefix.length))
    if (!choice || !binding.success || fields.length >= 100) return foreign
    fields.push({ block: b.id, binding: binding.data, choice })
  }
  return fields.length > 0 && compatible(fields) ? { mode: 'forms', fields } : foreign
}
export function formRestrictions(doc: DocReader) {
  const form = restrictedForm(doc)
  return !form
    ? []
    : [form.mode, ...form.fields.map(({ block, binding, choice }) => ({ block, binding, options: choice.options }))]
}
function bind(making: Making, id: BlockId, binding?: string) {
  making.change(id, (p) =>
    mapElements(p, (e) =>
      e.name !== 'w:sdtPr'
        ? e
        : binding === undefined
          ? drop(e, 'w:tag')
          : put(e, setting('w:tag', tagPrefix + binding)),
    ),
  )
}
const denied = () => refuse('not_allowed', 'This Word form accepts only the listed choices in its bound fields')
export function setForm(
  making: Making,
  points: readonly { readonly at: string; readonly binding: string }[] | undefined,
) {
  const { doc } = making,
    form = restrictedForm(doc)
  if (form?.mode === 'unsupported')
    return refuse('unsupported', 'Keep the original Word protection. This form cannot be managed here')
  if (points === undefined) {
    const path = doc.related('settings')
    if (!form || path === undefined) return refuse('invalid', 'There is no editable form to unlock')
    for (const field of form.fields) bind(making, field.block)
    making.before({ kind: 'slot', path: PartPath.parse(path), key: SlotKey.parse(lock), xml: null })
    return making.steps([])
  }
  if (settings(doc).length > 0) return refuse('invalid', 'This file already has Word protection settings')
  if (doc.blocks.some((b) => b.kind === 'paragraph' && choiceTag(b.element)?.startsWith(tagPrefix)))
    return refuse('invalid', 'This document contains existing Word form bindings')
  const fields: Field[] = []
  for (const { at, binding } of points) {
    const p = paragraphAt(doc, at)
    if (isRefusal(p)) return p
    const choice = choiceOf(p.element)
    if (
      !choice ||
      doc.blockAt(p.id) === undefined ||
      choiceTag(p.element) !== undefined ||
      fields.some((f) => f.block === p.id)
    )
      return refuse('invalid', 'Choose each untagged dropdown once in the document body')
    fields.push({ block: p.id, binding, choice })
  }
  if (!compatible(fields)) return refuse('invalid', 'A shared binding requires the same values and initial selection')
  for (const f of fields) bind(making, f.block, f.binding)
  making.slot('settings', element(lock, { 'w:edit': 'forms', 'w:enforcement': '1' }))
  return making.steps([])
}
export function respond(making: Making, form: Form, id: BlockId, selected: string) {
  const binding = form.fields.find((f) => f.block === id)?.binding
  if (!binding) return denied()
  for (const field of form.fields) {
    if (field.binding !== binding) continue
    const paragraph = making.now(field.block)
    if (!paragraph) return denied()
    const next = withChoice(paragraph, 'choice' + field.block, { selected })
    if (isRefusal(next)) return next
    making.change(field.block, () => next)
  }
  return making.steps([])
}
function validResponse(doc: DocReader, form: Form, steps: Steps): boolean {
  const targets = new Map(form.fields.map((f) => [f.block, f]))
  let binding: string | undefined, selected: string | undefined
  for (const step of steps.steps) {
    if (step.kind !== 'instead') return false
    const field = targets.get(step.of),
      prior = doc.find(step.of)
    if (!field || !prior) return false
    targets.delete(step.of)
    const choice = choiceOf(doc.treeOf(step))
    if (!choice) return false
    binding ??= field.binding
    selected ??= choice.selected
    if (field.binding !== binding || choice.selected !== selected) return false
    const next = withChoice(prior, 'choice' + step.of, { selected })
    if (isRefusal(next) || keptXml(next) !== step.xml) return false
  }
  return binding !== undefined && ![...targets.values()].some((f) => f.binding === binding)
}
export function authorizeForms(
  doc: DocReader,
  change: ProposedChange,
  principal: EditPrincipal | undefined,
): Refusal | undefined {
  if (change.kind === 'settled') return
  const form = restrictedForm(doc)
  const manages =
    change.edit === 'form' ||
    (change.edit === 'putBack' && change.touches.some((t) => 'writes' in t && t.writes.endsWith('/' + lock)))
  if (manages) {
    if (form?.mode === 'unsupported') return denied()
    if (
      principal?.role !== 'owner' ||
      principal.via !== 'person' ||
      principal.review === true ||
      !principal.member(principal.person)
    )
      return refuse('not_allowed', 'Only a document owner acting in person can manage the form')
    return
  }
  if (!form) return
  if (
    !principal ||
    !principal.member(principal.person) ||
    (principal.role !== 'editor' && principal.role !== 'owner') ||
    (change.edit !== 'control' && change.edit !== 'putBack')
  )
    return denied()
  const steps = Steps.safeParse(change.recorded)
  return steps.success && validResponse(doc, form, steps.data) ? undefined : denied()
}
