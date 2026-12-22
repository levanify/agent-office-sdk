import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Tick } from '../panel-fields.tsx'
import { Press } from '../press.tsx'
import type { SeriesFacts } from './chart-facts.ts'
const modes = [
  { value: 'none', says: 'None' },
  { value: 'fixed', says: 'Fixed amount' },
  { value: 'percent', says: 'Percentage' },
  { value: 'paired', says: 'Individual amounts' },
] as const
type Mode = (typeof modes)[number]['value']
export function SeriesAnalysis({
  one,
  off,
  set,
}: {
  readonly one: SeriesFacts
  readonly off: boolean
  readonly set: (to: Readonly<Record<string, unknown>>, says: string) => void
}): ReactNode {
  const { fit, errors } = one.analysis,
    paired = errors && 'plus' in errors ? errors : undefined
  const initial = !errors ? 'none' : 'fixed' in errors ? 'fixed' : 'percent' in errors ? 'percent' : 'paired'
  const [mode, choose] = useState<Mode>(initial),
    [size, change] = useState(
      !errors || 'plus' in errors ? '' : String('fixed' in errors ? errors.fixed : errors.percent),
    )
  const [up, setUp] = useState(paired?.plus.join(', ') ?? ''),
    [down, setDown] = useState(paired?.minus.join(', ') ?? '')
  const amounts = (text: string): readonly number[] =>
    text.split(',').map((v) => (v.trim() === '' ? Number.NaN : Number(v)))
  const plus = amounts(up),
    minus = amounts(down),
    valid = (amount: number): boolean => Number.isFinite(amount) && amount >= 0
  const ready =
    mode === 'none' ||
    (mode === 'paired'
      ? plus.length === one.count && minus.length === one.count && plus.every(valid) && minus.every(valid)
      : size.trim() !== '' && valid(Number(size)))
  const save = (): void => {
    set(
      { errors: mode === 'none' ? null : mode === 'paired' ? { plus, minus } : { [mode]: Number(size) } },
      'Change error bars',
    )
  }
  return (
    <>
      <Tick
        says="Linear trendline"
        on={fit === 'linear'}
        off={off}
        onTurn={(on) => {
          set({ fit: on ? 'linear' : null }, 'Linear trendline')
        }}
      />
      <Chosen says="Error bars" value={mode} options={modes} off={off} onChoose={choose} />
      {mode === 'paired' ? (
        <>
          <p className="ao-quiet">
            Enter {one.count} nonnegative amounts per list, separated by commas. Include blank points.
          </p>
          <Entry says="Plus" value={up} onChange={setUp} />
          <Entry says="Minus" value={down} onChange={setDown} />
        </>
      ) : mode === 'none' ? null : (
        <Entry says={mode === 'percent' ? 'Percent' : 'Error amount'} value={size} onChange={change} kind="number" />
      )}
      {mode !== 'none' || errors ? (
        <Press says="Apply error bars" look="plain" off={off || !ready} onPress={save} />
      ) : null}
    </>
  )
}
