import { useState, type ReactNode } from 'react'
import { Press, Question, usePart } from '@office/draw/editor'
import { equationsIn, parseFormula, type MathStyle } from '../model/equations.ts'
import { readBlockId } from '../model/ids.ts'
import { Chosen, Entry, type Open } from './panel-fields.tsx'
import { behindText, insertHere } from './caret-behind.ts'
import { wordsHere } from './link-target.ts'
import { equation } from './raw-edits.ts'

const styles = [
  { value: 'inline', says: 'In text' },
  { value: 'display', says: 'On its own line' },
] as const
const sample = '\\frac{x^{2}}{\\sqrt{y}}'
export function EquationDialog({ view, close }: Open & { readonly close: () => void }): ReactNode {
  const [initialHere] = useState(() => wordsHere(view, false))
  const id = readBlockId(initialHere.block)
  const paragraph = () => (id === undefined ? undefined : view.doc.find(id))
  const [original] = useState(paragraph)
  const [items] = useState(() => (original ? equationsIn(view.doc, original) : []))
  const [choice, choose] = useState('')
  const [style, setStyle] = useState<MathStyle>('inline')
  const [expression, setExpression] = useState(sample)
  const changed = usePart(
    view.followers,
    'state',
    () => !view.canEdit || !view.can('equation') || paragraph() !== original,
  )
  const selected = items.find((item) => String(item.index) === choice)
  const [initialLength] = useState(() => (original === undefined ? undefined : view.doc.inline(original).text.length))
  const only = initialLength === (selected ? 1 : 0)
  const warning = !parseFormula(expression)
    ? 'Use balanced braces and a non-empty value for each argument.'
    : style === 'display' && !only
      ? 'Choose an empty paragraph for a display equation.'
      : undefined
  const select = (value: string) => {
    choose(value)
    const found = items.find((item) => String(item.index) === value)
    setExpression(found?.expression ?? sample)
    setStyle(found?.mathStyle ?? 'inline')
  }
  const commit = (remove: boolean): void => {
    if (!view.canEdit || !view.can('equation') || paragraph() !== original || id === undefined) return
    const target = selected ? { index: selected.index } : { offset: initialHere.from }
    const edit = equation(id, remove ? null : expression, remove ? target : { ...target, mathStyle: style })
    const isDone = selected
      ? view.edit([edit], remove ? 'Remove equation' : 'Update equation')
      : insertHere(view, [edit], 'Insert equation', behindText(view, { block: id, at: initialHere.from }))
    if (isDone) close()
  }
  return (
    <Question
      title="Equation"
      onLeave={close}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={close} />
          {selected ? <Press says="Remove equation" look="plain" off={changed} onPress={() => commit(true)} /> : null}
          <Press
            says={selected ? 'Update equation' : 'Insert equation'}
            look="main"
            off={changed || warning !== undefined}
            onPress={() => commit(false)}
          />
        </>
      }
    >
      <div className="ao-stack">
        {items.length > 0 ? (
          <Chosen
            says="Equation to edit"
            value={choice}
            options={[
              { value: '', says: 'Insert at the cursor' },
              ...items.map(({ index, expression }) => ({
                value: String(index),
                says: String(index) + ' · ' + expression.slice(0, 50),
              })),
            ]}
            onChoose={select}
          />
        ) : null}
        <Entry says="Math expression" value={expression} onChange={setExpression} />
        <Chosen says="Placement" value={style} options={styles} onChoose={setStyle} />
        <p className="ao-quiet">
          Use <code>{'\\frac{a}{b}'}</code> for a fraction, <code>{'\\sqrt{x}'}</code> for a root and{' '}
          <code>{'x_{i}^{2}'}</code> for scripts.
        </p>
        {changed ? (
          <p role="alert">The paragraph or your access changed. Copy your draft before closing.</p>
        ) : warning !== undefined ? (
          <p role="alert">{warning}</p>
        ) : null}
      </div>
    </Question>
  )
}
