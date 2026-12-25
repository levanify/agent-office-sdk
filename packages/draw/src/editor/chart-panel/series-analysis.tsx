import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Tick } from '../panel-fields.tsx'
import { Press } from '../press.tsx'
import { fitKinds, type FitKind } from '../../charts/trend-lines.ts'
import type { SeriesFacts } from './chart-facts.ts'
const modes = [
  { value: 'none', says: 'None' },
  { value: 'fixed', says: 'Fixed amount' },
  { value: 'percent', says: 'Percentage' },
  { value: 'paired', says: 'Individual amounts' },
] as const
const sheetModes = [...modes, { value: 'ranges', says: 'Cell ranges' }] as const
const fitWords: Readonly<Record<FitKind, string>> = {
  linear: 'Linear trendline',
  exponential: 'Exponential trendline',
  logarithmic: 'Logarithmic trendline',
  power: 'Power trendline',
  polynomial: 'Polynomial trendline',
  moving_average: 'Moving average',
}
type Mode = (typeof sheetModes)[number]['value']
export function SeriesAnalysis({
  one,
  off,
  set,
}: {
  readonly one: SeriesFacts
  readonly off: boolean
  readonly set: (to: Readonly<Record<string, unknown>>, says: string) => void
}): ReactNode {
  const { fits, errors, ranges: initialRanges } = one.analysis,
    paired = errors && 'plus' in errors ? errors : undefined
  const [plusRange, setPlusRange] = useState(initialRanges?.plus ?? '')
  const [minusRange, setMinusRange] = useState(initialRanges?.minus ?? '')
  const initial = initialRanges
    ? 'ranges'
    : !errors
      ? 'none'
      : 'fixed' in errors
        ? 'fixed'
        : 'percent' in errors
          ? 'percent'
          : 'paired'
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
    (mode === 'ranges'
      ? plusRange.trim() !== '' && minusRange.trim() !== ''
      : mode === 'paired'
        ? plus.length === one.count && minus.length === one.count && plus.every(valid) && minus.every(valid)
        : size.trim() !== '' && valid(Number(size)))
  const save = (): void => {
    set(
      {
        errors:
          mode === 'none'
            ? null
            : mode === 'ranges'
              ? { plusRange: plusRange.trim(), minusRange: minusRange.trim() }
              : mode === 'paired'
                ? { plus, minus }
                : { [mode]: Number(size) },
      },
      'Change error bars',
    )
  }
  return (
    <>
      {fitKinds.map((kind) => (
        <Tick
          key={kind}
          says={fitWords[kind]}
          on={fits.includes(kind)}
          off={off || (fits.length > 0 && !fits.includes(kind))}
          onTurn={(on) => {
            set({ fit: on ? kind : null }, 'Trend line')
          }}
        />
      ))}
      <Chosen
        says="Error bars"
        value={mode}
        options={one.canBindErrors ? sheetModes : modes}
        off={off}
        onChoose={choose}
      />
      {mode === 'ranges' ? (
        <>
          <p className="ao-quiet">
            Use a row or column such as Sheet1!C2:C4 for each side. Include a nonnegative amount for every point.
          </p>
          <Entry says="Plus range" value={plusRange} onChange={setPlusRange} />
          <Entry says="Minus range" value={minusRange} onChange={setMinusRange} />
        </>
      ) : mode === 'paired' ? (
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
