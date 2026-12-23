import type { CellReply } from '@office/core'
import { Part, Press } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'

type Evaluation = NonNullable<CellReply['evaluation']>
type Step = Extract<Evaluation, { readonly state: 'complete' }>['steps'][number]

const reasons: Readonly<Record<string, string>> = {
  restricted: 'A linked or restricted cell prevents showing these steps.',
  unsupported: 'Steps are available for direct cells, numbers, signs, percentages, arithmetic and comparisons.',
  limit: 'This calculation exceeds 256 tokens or 64 steps.',
  not_current: 'Calculate the workbook to check the current result.',
  cycle: 'Review the circular calculation before inspecting steps.',
}
function show(value: unknown): string {
  if (value === null) return 'Blank'
  if (typeof value === 'object') return 'error' in value ? show(value.error) : ''
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  return typeof value === 'number' || typeof value === 'string' ? String(value) : ''
}
function explain(step: Step): string {
  const { operation } = step,
    result = show(step.result)
  if (operation === 'value') return result
  if (operation === 'read') return show(step['at']) + ' = ' + result
  if (step['left'] !== undefined)
    return show(step['left']) + ' ' + operation + ' ' + show(step['right']) + ' = ' + result
  const input = show(step['input'])
  const shown =
    operation === 'percent'
      ? input + '%'
      : (operation === 'negate' ? '−' : operation === 'positive' ? '+' : operation) + '(' + input + ')'
  return shown + ' = ' + result
}

export function ExpressionPanel({ evaluation }: { readonly evaluation: Evaluation }): ReactNode {
  const [index, go] = useState(0)
  if (evaluation.state === 'unavailable')
    return <p className="ao-quiet">{reasons[evaluation.reason] ?? 'Steps are not available for this calculation.'}</p>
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
