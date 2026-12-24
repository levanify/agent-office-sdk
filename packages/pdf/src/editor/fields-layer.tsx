import { usePart } from '@office/draw/editor'
import { useState, type CSSProperties, type ReactNode } from 'react'
import { answerProblem } from '../model/form-field.ts'
import { canEdit, send, type Desk } from './desk.ts'
import type { Field, Sheet } from './page-reads.ts'

type Widget = Field['widgets'][number]

function placed({ left, right, top, bottom }: Widget, { width, height, matrix }: Sheet): CSSProperties {
  const [a = 1, b = 0, c = 0, d = -1, e = 0, f = 0] = matrix
  const [x1, y1] = [a * left + c * top + e, b * left + d * top + f]
  const [x2, y2] = [a * right + c * bottom + e, b * right + d * bottom + f]
  return {
    left: `${(Math.min(x1, x2) / width) * 100}%`,
    top: `${(Math.min(y1, y2) / height) * 100}%`,
    width: `${(Math.abs(x2 - x1) / width) * 100}%`,
    height: `${(Math.abs(y2 - y1) / height) * 100}%`,
  }
}

function Answer({
  field,
  widget,
  style,
  locked,
  answer,
}: {
  readonly field: Field
  readonly widget: Widget
  readonly style: CSSProperties
  readonly locked: boolean
  readonly answer: (value: string | boolean) => void
}): ReactNode {
  const [typed, type] = useState<string>()
  const { name, kind, value, readOnly, required, maxLength, options } = field
  const shared = {
    className: 'pdf-field',
    style,
    'aria-label': name,
    title: name,
    disabled: readOnly || locked,
    required,
  }
  if (kind === 'checkbox')
    return <input type="checkbox" {...shared} checked={value === true} onChange={() => answer(value !== true)} />
  if (kind === 'radio')
    return (
      <input
        type="radio"
        {...shared}
        aria-label={`${name}: ${widget.on ?? ''}`}
        checked={value === widget.on}
        onChange={() => {
          if (widget.on !== undefined) answer(widget.on)
        }}
      />
    )
  if (kind === 'choice')
    return (
      <select {...shared} value={String(value)} onChange={(event) => answer(event.currentTarget.value)}>
        {options.includes(String(value)) ? null : <option value={String(value)}>{String(value)}</option>}
        {options.map((option) => (
          <option key={option}>{option}</option>
        ))}
      </select>
    )
  const finish = (): void => {
    if (typed !== undefined && typed !== value) answer(typed)
    type(undefined)
  }
  return (
    <input
      type="text"
      {...shared}
      data-typing={typed !== undefined}
      maxLength={maxLength}
      value={typed ?? String(value)}
      onFocus={() => type(String(value))}
      onChange={(event) => type(event.currentTarget.value)}
      onBlur={finish}
      onKeyDown={(event) => {
        if (event.key === 'Escape') type(undefined)
        if (event.key === 'Enter') event.currentTarget.blur()
      }}
    />
  )
}

export function FieldsLayer({
  desk,
  page,
  sheet,
}: {
  readonly desk: Desk
  readonly page: number
  readonly sheet: Sheet
}): ReactNode {
  const { reads, report } = desk
  const { value: fields = [] } = usePart(reads.fields, 'fields', () => reads.fields.read('fields'))
  const inOrder = fields
    .flatMap((field) => field.widgets.map((widget) => ({ field, widget })))
    .filter(({ widget }) => widget.page === page)
    .toSorted((a, b) => a.widget.tab - b.widget.tab)
  return inOrder.map(({ field, widget }) => (
    <Answer
      key={widget.id}
      locked={!canEdit(desk, 'fill')}
      field={field}
      widget={widget}
      style={placed(widget, sheet)}
      answer={(value) => {
        const problem = answerProblem(field, value)
        if (problem === undefined) send(desk, 'Fill in a PDF form', [{ edit: 'fill', fieldId: field.fieldId, value }])
        else report(`${field.name}: ${problem.message}`)
      }}
    />
  ))
}
