import type { ReactNode } from 'react'
import { Amount, Chosen, usePart } from '@office/draw/editor'
import { firstText } from './look.ts'
import type { Open } from './panel-fields.tsx'
import type { Curve } from '../model/text-warp.ts'
import { setShapeStyle } from './raw-edits.ts'

const options = [
  { value: 'none', says: 'Straight' },
  { value: 'up', says: 'Curve up' },
  { value: 'down', says: 'Curve down' },
  { value: 'wave', says: 'Wave' },
  { value: 'doubleWave', says: 'Double wave' },
  { value: 'slantUp', says: 'Slant up' },
  { value: 'slantDown', says: 'Slant down' },
] as const
export function WarpPanel({ view }: Open): ReactNode {
  const current = usePart(view.followers, 'state', () => firstText(view.chosen, undefined)?.settings.warp ?? 'none')
  const off = usePart(view.followers, 'state', () => !view.look.canEdit)
  const curve = current !== 'none' && 'preset' in current ? current : undefined
  const value = current === 'none' ? 'none' : (curve?.preset ?? 'imported')
  const change = (warp: Curve | 'none') => {
    view.edit([setShapeStyle(view.addresses, { textBox: { warp } })], 'Text path')
  }
  return (
    <div className="ao-pair">
      <Chosen
        says="Text path"
        value={value}
        options={value === 'imported' ? [{ value: 'imported', says: 'Imported path' }, ...options] : options}
        off={off}
        onChoose={(preset) => {
          if (preset === 'imported') return
          change(preset === 'none' ? 'none' : { preset, bend: Math.min(12, Math.max(1, curve?.bend ?? 10)) })
        }}
      />
      {curve ? (
        <Amount
          says="Path depth"
          unit="%"
          value={curve.bend}
          least={1}
          most={12}
          off={off}
          onDone={(bend) => change({ ...curve, bend })}
        />
      ) : null}
    </div>
  )
}
