import { useState } from 'react'
import { recordDetail, type RecordDetail, type RecordGrid } from '@office/core'
import { Press } from '@office/draw/editor'
import type { Definition } from '../model/records.ts'

interface DetailProps {
  readonly initialLayout: RecordGrid
  readonly fields: Definition['fields']
  readonly apply: (detail: RecordDetail | undefined) => void
  readonly cancel: () => void
}

function moved<T>(items: readonly T[], from: number, shift: number) {
  const copy = items.slice()
  const [item] = copy.splice(from, 1)
  if (item !== undefined) copy.splice(from + shift, 0, item)
  return copy
}

export function DetailLayout({ initialLayout, fields, apply, cancel }: DetailProps) {
  const [sections, setSections] = useState<RecordDetail['sections']>(
    initialLayout.detail?.sections ?? [{ label: 'Contact', fields: initialLayout.columns }],
  )
  const [issue, warn] = useState<string>()
  const labels = new Map<string, string>(fields.map((field) => [field.id, field.label]))
  const visible = new Set(sections.flatMap((section) => section.fields))
  const assign = (field: string, value: string) => {
    setSections(
      sections.map((section, i) => ({
        ...section,
        fields: String(i) === value ? [...section.fields, field] : section.fields.filter((id) => id !== field),
      })),
    )
  }
  const selector = (field: string, index?: number) => (
    <select
      className="ao-input"
      aria-label={'Section for ' + (labels.get(field) ?? field)}
      value={index ?? 'hidden'}
      onChange={(event) => assign(field, event.currentTarget.value)}
    >
      <option value="hidden">Hidden</option>
      {sections.map(({ label }, i) => (
        <option key={i} value={i}>
          {i + 1}. {label}
        </option>
      ))}
    </select>
  )
  const save = () => {
    const parsed = recordDetail.safeParse({ version: 1, sections })
    if (!parsed.success) return warn('Give sections distinct names and include at least one field in each.')
    apply(parsed.data)
  }
  return (
    <section className="ao-column-picker ao-detail-layout" aria-label="Detail layout">
      <strong>Contact details</strong>
      <small>Choose which fields appear in each section of this view.</small>
      {sections.map((section, i) => {
        const label = 'Section ' + String(i + 1)
        const change = (next: RecordDetail['sections'][number]) =>
          setSections(sections.map((s, index) => (index === i ? next : s)))
        return (
          <fieldset key={i}>
            <legend>{label}</legend>
            <div className="ao-grid-tools">
              <input
                className="ao-input"
                aria-label={label + ' name'}
                maxLength={256}
                value={section.label}
                onChange={(e) => change({ ...section, label: e.currentTarget.value })}
              />
              <button
                type="button"
                aria-label={'Move ' + label + ' up'}
                disabled={i === 0}
                onClick={() => setSections(moved(sections, i, -1))}
              >
                ↑
              </button>
              <button
                type="button"
                aria-label={'Move ' + label + ' down'}
                disabled={i === sections.length - 1}
                onClick={() => setSections(moved(sections, i, 1))}
              >
                ↓
              </button>
              <button
                type="button"
                aria-label={'Remove ' + label}
                disabled={sections.length === 1}
                onClick={() => setSections(sections.filter((_, index) => index !== i))}
              >
                Remove
              </button>
            </div>
            {section.fields.map((field, index) => {
              const name = labels.get(field) ?? field
              const shift = (step: number) => change({ ...section, fields: moved(section.fields, index, step) })
              return (
                <div key={field} className="ao-grid-tools">
                  <span>{name}</span>
                  {selector(field, i)}
                  <button
                    type="button"
                    aria-label={'Move ' + name + ' up'}
                    disabled={index === 0}
                    onClick={() => shift(-1)}
                  >
                    ↑
                  </button>
                  <button
                    type="button"
                    aria-label={'Move ' + name + ' down'}
                    disabled={index === section.fields.length - 1}
                    onClick={() => shift(1)}
                  >
                    ↓
                  </button>
                </div>
              )
            })}
          </fieldset>
        )
      })}
      <Press
        says="Add section"
        off={sections.length >= 64}
        onPress={() => setSections([...sections, { label: 'Section ' + String(sections.length + 1), fields: [] }])}
      />
      {visible.size < fields.length ? <h3>Hidden fields</h3> : null}
      {fields
        .filter((f) => !visible.has(f.id))
        .map((field) => (
          <div key={field.id} className="ao-grid-tools">
            <span>{field.label}</span>
            {selector(field.id)}
          </div>
        ))}
      {issue === undefined ? null : <p role="alert">{issue}</p>}
      <div className="ao-record-actions">
        <Press says="Follow columns" onPress={() => apply(undefined)} />
        <Press says="Cancel" onPress={cancel} />
        <Press says="Save layout" look="main" onPress={save} />
      </div>
    </section>
  )
}
