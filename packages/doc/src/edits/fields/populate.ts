import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { element } from '@office/ooxml'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { fragmentPart, kinds } from '../../model/fragments.ts'
import { Making } from '../../model/making.ts'
import { addressOfBlock, type Invalid } from '../../model/targets.ts'
import { shownValue, type Slot } from '../../model/slots.ts'
import { fillSteps, type Given, type Row } from '../../model/template-fill.ts'
import { fieldsOf, revisionIn, templateIn, type Template } from '../../model/template-slots.ts'
import { runOf } from '../../model/text-changes.ts'
import { asSteps } from '../undo/put-back.ts'

const scalar = Schema.Union([Schema.String.check(Schema.isMaxLength(2_000)), Schema.Finite, Schema.Null])
function wrongRows(
  name: string,
  fields: readonly Slot[],
  rows: readonly Row[],
  requireAll: boolean,
): string | undefined {
  for (const [i, row] of rows.entries()) {
    const at = `"${name}" row ${i + 1}`
    for (const [key, value] of Object.entries(row)) {
      const slots = fields.filter((f) => f.name === key)
      if (slots.length === 0) return `${at} has no slot for "${key}"`
      for (const slot of slots) {
        const shown = shownValue(slot, value)
        if ('wrong' in shown) return `${at}: "${key}" ${shown.wrong}`
      }
    }
    const missing = requireAll ? fields.filter((f) => !f.optional && !Object.hasOwn(row, f.name)) : []
    if (missing.length > 0)
      return `${at} needs a value for ${[...new Set(missing.map((f) => `"${f.name}"`))].join(', ')}`
  }
  return undefined
}
function whyNot(doc: DocReader, template: Template, { values, requireAll }: Given): Invalid | undefined {
  const { slots, sections, problems } = template,
    own = slots.filter((s) => s.within === undefined),
    [problem] = problems
  if (problem !== undefined) return refuse('invalid', `${problem.says} (${addressOfBlock(doc, problem.at)})`)
  for (const [name, value] of Object.entries(values)) {
    const section = sections.find((s) => s.name === name),
      named = own.filter((s) => s.slot.name === name)
    if (section !== undefined && named.length > 0)
      return refuse('invalid', `"${name}" names a slot and a section. Rename one of them`)
    if (section !== undefined) {
      if (typeof value !== 'object' || value === null) return refuse('invalid', `"${name}" takes a list of rows`)
      const fields = fieldsOf(section).map((f) => f.slot),
        wrong = wrongRows(name, fields, value, requireAll)
      if (wrong !== undefined) return refuse('invalid', wrong)
      continue
    }
    if (named.length === 0) return refuse('invalid', `This document has no slot "${name}". Read @slots for their names`)
    for (const { slot, at } of named) {
      const shown =
        typeof value === 'object' && value !== null ? { wrong: 'takes one value and no rows' } : shownValue(slot, value)
      if ('wrong' in shown) return refuse('invalid', `"${name}" ${shown.wrong} (${addressOfBlock(doc, at)})`)
    }
  }
  if (!requireAll) return undefined
  const missing = [
    ...slots
      .filter(
        ({ slot, filled, within }) =>
          filled === undefined &&
          !slot.optional &&
          (within === undefined ? !Object.hasOwn(values, slot.name) : !Object.hasOwn(values, within)),
      )
      .map(({ slot, at }) => ({ name: slot.name, at })),
    ...sections.filter((s) => s.rows === undefined && !Object.hasOwn(values, s.name)),
  ]
  return missing.length === 0
    ? undefined
    : refuse(
        'invalid',
        `These slots have no value: ${missing
          .slice(0, 20)
          .map(({ name, at }) => `"${name}" (${addressOfBlock(doc, at)})`)
          .join(', ')}`,
      )
}
export const populate = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'populate',
  says: 'Fill {{name}}, {{total:number}}, {{due:date}}, optional {{note?}} slots and {{#items}} to {{/items}} rows from values. Run again to update. Inspect @slots.',
  input: taking({
    values: Schema.Record(
      Schema.String,
      Schema.Union([scalar, Schema.Array(Schema.Record(Schema.String, scalar)).check(Schema.isMaxLength(500))]),
    ),
    dataRevision: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(0))),
    requireAll: Schema.optional(Schema.Literal(true)),
  }),
  resolve: (doc, { values, dataRevision, requireAll }, context) => {
    const last = revisionIn(doc)
    if (dataRevision !== undefined && last !== undefined && dataRevision < last)
      return refuse('changed_since', `The document holds data revision ${last}, which is newer than ${dataRevision}`)
    const template = templateIn(doc),
      given = { values, requireAll: requireAll === true },
      no = whyNot(doc, template, given)
    if (no !== undefined) return no
    const making = new Making(doc, context),
      steps = fillSteps(making, template, given)
    if (isRefusal(steps)) return steps
    if (dataRevision !== undefined && dataRevision !== last) {
      making.library()
      const held = element('w:p', {}, [runOf(String(dataRevision), undefined)])
      making.slot('glossary', fragmentPart('revision', [held], kinds.data))
    }
    return making.steps(steps)
  },
  example: { values: { client: 'Ada' } },
})
