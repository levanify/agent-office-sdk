import type { CellReply } from '@office/core'
import { Part, Press } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'

type Evaluation = NonNullable<CellReply['evaluation']>
type Step = Extract<Evaluation, { readonly state: 'complete' }>['steps'][number]

const reasons = {
  restricted: 'A linked or restricted cell prevents showing these steps.',
  unsupported: 'Steps are available for direct cells, numbers, signs, percentages, arithmetic and comparisons.',
  limit: 'This calculation exceeds 256 tokens or 64 steps.',
  not_current: 'Calculate the workbook to check the current result.',
  cycle: 'Review the circular calculation before inspecting steps.',
} as const
const show = (value: Step['result']): string =>
  value === null
    ? 'Blank'
    : typeof value === 'object'
      ? value.error
      : typeof value === 'boolean'
        ? value
          ? 'TRUE'
          : 'FALSE'
        : String(value)
function explain(step: Step): string {
  const result = show(step.result)
  if ('left' in step) return show(step.left) + ' ' + step.operation + ' ' + show(step.right) + ' = ' + result
  switch (step.operation) {
    case 'value':
      return result
    case 'read':
      return step.at + ' = ' + result
    case 'negate':
      return '−(' + show(step.input) + ') = ' + result
    case 'positive':
      return '+(' + show(step.input) + ') = ' + result
    case 'percent':
      return show(step.input) + '% = ' + result
  }
}

export function ExpressionPanel({ evaluation }: { readonly evaluation: Evaluation }): ReactNode {
  const [index, go] = useState(0)
  if (evaluation.state === 'unavailable') return <p className="ao-quiet">{reasons[evaluation.reason]}</p>
  const { steps } = evaluation,
    step = steps[index]
  if (step === undefined) return null
  return (
    <Part title="Calculation steps">
      <p className="ao-quiet">
        Step {index + 1} of {steps.length}
      </p>
      <p className="ao-code" role="status">
        {explain(step)}
      </p>
      <div className="ao-panel-buttons">
        <Press
          says="Previous step"
          look="plain"
          off={index === 0}
          onPress={() => {
            go(index - 1)
          }}
        />
        <Press
          says="Next step"
          look="plain"
          off={index + 1 >= steps.length}
          onPress={() => {
            go(index + 1)
          }}
        />
      </div>
    </Part>
  )
}
