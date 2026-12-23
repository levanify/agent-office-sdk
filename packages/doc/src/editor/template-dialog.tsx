import { useState, type ReactNode } from 'react'
import { Press, Question, useRead, usePart } from '@office/draw/editor'
import type { DocReader } from '../model/doc.ts'
import { shownValue, type Slot, type SlotValue } from '../model/slots.ts'
import { templateIn } from '../model/template-slots.ts'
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
  return { fields: [...fields.values()], sections, problem: problems[0]?.says }
}
const valueFrom = ({ type }: Slot, text: string): SlotValue =>
  type === 'text' ? text : text.trim() === '' ? null : type === 'number' ? (numberIn(text) ?? text) : text.trim()
export function TemplateDialog({ view, close }: Open & { readonly close: () => void }): ReactNode {
  const revision = useRead(view.host, (file) => file.revision)
  const canEdit = usePart(view.followers, 'state', () => view.canEdit)
  const [original] = useState(() => ({ revision, ...readTemplate(view.doc) }))
  const [typed, setTyped] = useState<Readonly<Record<string, string>>>({})
  const changed = original.fields.flatMap(({ slot }) => {
      const text = typed[slot.name]
      return text === undefined ? [] : [{ slot, value: valueFrom(slot, text) }]
    }),
    wrong = changed.flatMap(({ slot, value }) => {
      const shown = shownValue(slot, value)
      return 'wrong' in shown ? [`${slot.name} ${shown.wrong}`] : []
    }),
    stale = original.revision !== revision || !canEdit
  const fill = (): void => {
    if (!view.canEdit || view.host.view().revision !== original.revision) return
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
            off={stale || changed.length === 0 || wrong.length > 0 || original.problem !== undefined}
            onPress={fill}
          />
        </>
      }
    >
      <div className="ao-stack">
        {original.fields.length === 0 && original.sections.length === 0 ? (
          <p>Write a slot such as {'{{client}}'} in the text to fill it here.</p>
        ) : null}
        {original.fields.map(({ slot, says, value, hint }) => (
          <Entry
            key={slot.name}
            says={says}
            hint={hint}
            value={typed[slot.name] ?? value}
            onChange={(text) => setTyped({ ...typed, [slot.name]: text })}
          />
        ))}
        {original.sections.map(({ name, rows }) => (
          <p key={name} className="ao-quiet">
            {name}: {rows === undefined ? 'no rows yet' : `${rows} rows`}. Rows come from the API.
          </p>
        ))}
        {original.problem === undefined ? null : <p>{original.problem}</p>}
        {wrong.map((says) => (
          <p key={says}>{says}</p>
        ))}
        {stale ? <p>The document changed. Reopen Template data to read the current slots.</p> : null}
      </div>
    </Question>
  )
}
