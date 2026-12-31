import { readAs, isRefusal, refuse, type EditPrincipal, type ProposedChange, type Refusal } from '@office/core'
import { child, childrenOf, elementsOf, element, mapElements, type Element } from '@office/ooxml'
import { Result, Schema } from 'effect'
import type { DocReader } from './doc.ts'
import { SlotKey, PartPath, type BlockId } from './ids.ts'
import type { Making } from './making.ts'
import { keptXml, Steps } from './steps.ts'
import { paragraphAt } from './targets.ts'
import { drop, isOn, put, setting, valueOf } from './tree.ts'
import { choiceOf, withChoice, type WordChoice } from './word-choices.ts'

export const Binding = Schema.String.check(Schema.isPattern(/^[A-Za-z][A-Za-z0-9_]{0,31}$/))
const tagPrefix = 'ao-form:'
const lock = 'w:documentProtection'
const settings = (doc: DocReader) => childrenOf(doc.tree(doc.related('settings') ?? ''), lock)
interface Field {
  readonly block: BlockId
  readonly binding: string
  readonly choice: WordChoice
}
export interface Form {
  readonly mode: 'forms' | 'unsupported'
  readonly fields: readonly Field[]
}
const choiceTag = (p: Element) => valueOf(child(child(p, 'w:sdt'), 'w:sdtPr'), 'w:tag')
function compatible(fields: readonly Field[], alike: 'values' | 'values and selection') {
  const known = new Map<string, string>()
  for (const { binding, choice } of fields) {
    const signature = JSON.stringify([
      alike === 'values' ? '' : choice.selected,
      choice.options.map((item) => item.value).toSorted(),
    ])
    if (known.has(binding) && known.get(binding) !== signature) return false
    known.set(binding, signature)
  }
  return true
}
const limits = ({ attributes: a }: Element) =>
  isOn(a['w:enforcement'] ?? '0') && ((a['w:edit'] ?? 'none') !== 'none' || isOn(a['w:formatting'] ?? '0'))
export const isRestricted = (doc: DocReader): boolean => settings(doc).some(limits)
export function restrictedForm(doc: DocReader): Form | undefined {
  const protections = settings(doc)
  const active = protections.find(limits)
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
      binding = readAs(Binding, tag.slice(tagPrefix.length))
    if (!choice || Result.isFailure(binding) || fields.length >= 100) return foreign
    fields.push({ block: b.id, binding: binding.success, choice })
  }
  return fields.length > 0 && compatible(fields, 'values') ? { mode: 'forms', fields } : foreign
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
const denied = ({ mode }: Form) =>
  refuse(
    'not_allowed',
    mode === 'forms'
      ? 'This Word form accepts only the listed choices in its bound fields'
      : 'This file has Word protection that cannot be managed here, so its content stays as it is',
  )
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
    making.before({
      kind: 'slot',
      path: Schema.decodeUnknownSync(PartPath)(path),
      key: Schema.decodeUnknownSync(SlotKey)(lock),
      xml: null,
    })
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
  if (!compatible(fields, 'values and selection'))
    return refuse('invalid', 'A shared binding requires the same values and initial selection')
  for (const f of fields) bind(making, f.block, f.binding)
  making.slot('settings', element(lock, { 'w:edit': 'forms', 'w:enforcement': '1' }))
  return making.steps([])
}
export function respond(making: Making, form: Form, id: BlockId, selected: string) {
  const binding = form.fields.find((f) => f.block === id)?.binding
  if (binding === undefined) return denied(form)
  for (const field of form.fields) {
    if (field.binding !== binding) continue
    const paragraph = making.now(field.block)
    if (!paragraph) return denied(form)
    const next = withChoice(paragraph, 'choice' + field.block, { selected })
    if (isRefusal(next)) return next
    making.change(field.block, () => next)
  }
  return making.steps([])
}
function validResponse(doc: DocReader, form: Form, { steps }: Steps, edit: 'control' | 'putBack'): boolean {
  const targets = new Map(form.fields.map((f) => [f.block, f]))
  const answered = new Map<string, Set<string>>()
  for (const step of steps) {
    if (step.kind !== 'instead') return false
    const field = targets.get(step.of),
      prior = doc.find(step.of),
      given = doc.treeOf(step),
      choice = choiceOf(given)
    if (!field || !prior || !choice) return false
    targets.delete(step.of)
    const pick = (p: Element) => withChoice(p, 'choice' + step.of, { selected: choice.selected })
    const next = pick(prior),
      same = edit === 'putBack' ? pick(given) : given
    if (isRefusal(next) || isRefusal(same) || keptXml(next) !== keptXml(same)) return false
    answered.set(field.binding, (answered.get(field.binding) ?? new Set()).add(choice.selected))
  }
  if (edit === 'putBack') return answered.size > 0
  return (
    answered.size === 1 &&
    [...answered.values()].every((values) => values.size === 1) &&
    ![...targets.values()].some((f) => answered.has(f.binding))
  )
}
export function authorizeForms(
  doc: DocReader,
  change: ProposedChange,
  principal: EditPrincipal | undefined,
): Refusal | undefined {
  if (change.kind === 'settled') return
  const form = restrictedForm(doc)
  if (change.edit === 'form' || change.touches.some((t) => 'writes' in t && t.writes.endsWith('/' + lock))) {
    if (form?.mode === 'unsupported') return denied(form)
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
    return denied(form)
  const steps = readAs(Steps, change.recorded)
  return Result.isSuccess(steps) && validResponse(doc, form, steps.success, change.edit) ? undefined : denied(form)
}
