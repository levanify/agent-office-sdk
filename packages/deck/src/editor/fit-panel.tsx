import type { ReactNode } from 'react'
import { Amount, Press, usePart } from '@office/draw/editor'
import { fitRanges } from '../layout/fit-ranges.ts'
import type { LaidText } from '../layout/shape-text.ts'
import { firstText } from './look.ts'
import type { Open } from './panel-fields.tsx'
import { setShapeStyle } from './raw-edits.ts'

function summary(text: LaidText | undefined) {
  if (!text) return ''
  let smallest = Infinity
  for (const part of fitRanges(text, text.frame.height)) {
    const points = Math.round(part.rendered * 100) / 100
    if (part.overflow.length > 0) {
      const end = part.text.length > 40 ? '…' : ''
      return `Line ${part.line} ${part.clipped ? 'is clipped' : 'overflows'} at ${points} pt. “${part.text.slice(0, 40)}${end}”`
    }
    smallest = Math.min(smallest, points)
  }
  return Number.isFinite(smallest) ? `Text fits. Smallest size ${smallest} pt.` : ''
}
export function FitPanel({ view }: Open): ReactNode {
  const text = usePart(view.followers, 'state', () => firstText(view.chosen, undefined))
  const off = usePart(view.followers, 'state', () => !view.look.canEdit)
  const minimum = text?.settings.minFont
  const change = (minFont?: number) => {
    const textBox = { fit: 'shrink', ...(minFont === undefined ? {} : { minFont }) }
    view.edit([setShapeStyle(view.addresses, { textBox })], 'Minimum font size')
  }
  return (
    <>
      {text?.settings.fit === 'shrink' ? (
        <div className="ao-pair">
          <Amount says="Minimum font size" value={minimum} unit="pt" least={1} most={4000} off={off} onDone={change} />
          <Press says="Automatic minimum" look="plain" off={off || minimum === undefined} onPress={() => change()} />
        </div>
      ) : null}
      <p role="status" aria-label="Text fitting">
        {summary(text)}
      </p>
    </>
  )
}
