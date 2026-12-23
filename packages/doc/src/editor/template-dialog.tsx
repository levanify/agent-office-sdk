import type { ReactNode } from 'react'
import { Press, Question } from '@office/draw/editor'
import type { DocReader } from '../model/doc.ts'
import { shownValue, type Slot, type SlotValue } from '../model/slots.ts'
import { templateIn } from '../model/template-slots.ts'
import { useAnswers, useCanEdit, useDocumentNow } from './answers-to-fields.ts'
import { Entry, numberIn, type Open } from './panel-fields.tsx'
import { populate } from './raw-edits.ts'

interface Field {
  readonly slot: Slot
  readonly says: string
  readonly value: string
  readonly hint: string
}
function readTemplate(doc: DocReader) {
  const { slots, sections, problems } = templateIn(doc),
    fields = new Map<string, Field>()
  for (const { slot, filled, within } of slots) {
    if (within !== undefined || fields.has(slot.name)) continue
    const says = `${slot.name}${slot.type === 'text' ? '' : ` (${slot.type})`}`
    const hint = filled ?? (slot.type === 'date' ? '2026-12-31' : slot.optional ? 'Optional' : '')
    fields.set(slot.name, { slot, says, hint, value: slot.type === 'text' ? (filled ?? '') : '' })
  }
  return { fields, sections: sections.map(({ name, rows }) => ({ name, rows })), problem: problems[0]?.says }
}
const valueFrom = ({ type }: Slot, text: string): SlotValue =>
  type === 'text' ? text : text.trim() === '' ? null : type === 'number' ? (numberIn(text) ?? text) : text.trim()
export function TemplateDialog({ view, close }: Open & { readonly close: () => void }): ReactNode {
  const now = useDocumentNow(view, readTemplate),
    canEdit = useCanEdit(view),
    typed = useAnswers<Field, string>(now.fields),
    fields = [...typed.fields.values()]
  const changed = fields.flatMap(({ slot }) => {
      const text = typed.answers.get(slot.name)
      return text === undefined ? [] : [{ slot, value: valueFrom(slot, text) }]
    }),
    wrong = changed.flatMap(({ slot, value }) => {
      const shown = shownValue(slot, value)
      return 'wrong' in shown ? [`${slot.name} ${shown.wrong}`] : []
    }),
    stale = !canEdit || typed.changed
  const fill = (): void => {
    if (stale) return
    close()
    view.edit(
      [populate({ values: Object.fromEntries(changed.map(({ slot, value }) => [slot.name, value])) })],
      'Fill the template',
    )
  }
  return (
    <Question
      title="Template data"
      onLeave={close}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={close} />
          <Press
            says="Fill"
            look="main"
            off={stale || changed.length === 0 || wrong.length > 0 || now.problem !== undefined}
            onPress={fill}
          />
        </>
      }
    >
      <div className="ao-stack">
        {fields.length === 0 && now.sections.length === 0 ? (
          <p>Write a slot such as {'{{client}}'} in the text to fill it here.</p>
        ) : null}
        {fields.map((field) => (
          <Entry
            key={field.slot.name}
            says={field.says}
            hint={field.hint}
            value={typed.answers.get(field.slot.name) ?? field.value}
            onChange={(text) => typed.give(field.slot.name, field, text)}
          />
        ))}
        {now.sections.map(({ name, rows }) => (
          <p key={name} className="ao-quiet">
            {name}: {rows === undefined ? 'no rows yet' : `${rows} rows`}. Rows come from the API.
          </p>
        ))}
        {now.problem === undefined ? null : <p>{now.problem}</p>}
        {wrong.map((says) => (
          <p key={says}>{says}</p>
        ))}
        {stale ? <p>The document changed. Reopen Template data to read the current slots.</p> : null}
      </div>
    </Question>
  )
}
