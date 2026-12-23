import { iterationAt } from '../calculator/iteration-at.ts'
import { columnLetters } from '../model/address.ts'
import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Press, Question, Tick, useRead } from '@office/draw/editor'
import type { Open } from './panel-fields.tsx'
import { setCalculation } from './raw-edits.ts'
const whenExcel = [
  { value: 'auto', says: 'After every change' },
  { value: 'autoNoTable', says: 'After every change, but not sensitivity tables' },
  { value: 'manual', says: 'Only when asked' },
] as const
const regions = [
  { value: 'US', says: 'United States ($)' },
  { value: 'GB', says: 'United Kingdom (£)' },
] as const
const letterSets = [
  { value: 'windows-1252', says: 'Windows (1252)' },
  { value: 'mac-roman', says: 'Mac Roman' },
] as const
interface Calculating {
  readonly seed: string
  readonly currencyRegion: 'US' | 'GB'
  readonly characterSet: 'windows-1252' | 'mac-roman'
  readonly mode: 'auto' | 'autoNoTable' | 'manual'
  readonly loops: boolean
  readonly count: string
  readonly change: string
  readonly zone: string
}
function startOf({ book }: Open['view']): Calculating {
  const { mode, loops, loopCount, loopChange, zone } = book.calculation
  return {
    seed: String(book.calculation.random),
    currencyRegion: book.calculation.currencyRegion ?? 'US',
    characterSet: book.calculation.characterSet ?? 'windows-1252',
    mode,
    loops,
    count: String(loopCount),
    change: String(loopChange),
    zone,
  }
}
export function CalculationDialog({ view }: Open): ReactNode {
  const close = (): void => view.openDialog(undefined)
  const [selected] = useState(() => ({ sheet: view.sheet.id, ...view.state.choice.active }))
  const report = useRead(view.host, ({ reader }) => {
    const sheet = reader.sheet(selected.sheet),
      run = sheet === undefined ? undefined : iterationAt(reader, sheet, selected)
    if (!run) return undefined
    const cell = columnLetters(selected.column) + selected.row
    const result = run.state === 'limit' ? 'reached the limit' : 'converged'
    const gap = run.residual === undefined ? '' : ' Last change ' + run.residual + '.'
    return cell + ' ' + result + ' after ' + run.rounds + (run.rounds === 1 ? ' round.' : ' rounds.') + gap
  })
  const now = useRead(view.host, ({ reader }) => reader.calculation),
    [draft, setDraft] = useState(() => startOf(view)),
    { mode, loops, count, change, zone } = draft,
    set = (to: Partial<typeof draft>): void => {
      setDraft({ ...draft, ...to })
    }
  const times = Number(count),
    least = Number(change),
    ready =
      /^\d+$/.test(draft.seed) &&
      Number(draft.seed) <= 4_294_967_295 &&
      Number.isInteger(times) &&
      times >= 1 &&
      times <= 32_767 &&
      least >= 0 &&
      least <= 1_000 &&
      zone.trim() !== ''
  const go = (): void => {
    const to = {
      ...(Number(draft.seed) === now.random ? {} : { seed: Number(draft.seed) }),
      ...(draft.currencyRegion === (now.currencyRegion ?? 'US') ? {} : { currencyRegion: draft.currencyRegion }),
      ...(draft.characterSet === (now.characterSet ?? 'windows-1252') ? {} : { characterSet: draft.characterSet }),
      ...(mode === now.mode ? {} : { inExcel: mode }),
      ...(loops === now.loops ? {} : { loops }),
      ...(times === now.loopCount ? {} : { loopCount: times }),
      ...(least === now.loopChange ? {} : { loopChange: least }),
      ...(zone.trim() === now.zone ? {} : { zone: zone.trim() }),
    }
    close()
    if (Object.keys(to).length > 0) view.edit([setCalculation(to)], 'Change how the file calculates')
  }
  return (
    <Question
      title="How this file calculates"
      onLeave={close}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={close} />
          <Press says="Save" look="main" off={!ready} onPress={go} />
        </>
      }
    >
      <div className="ao-stack">
        {report === undefined ? null : <p className="ao-quiet">{report}</p>}
        <Tick
          says="Formulas may go in a circle"
          on={loops}
          onTurn={(on) => {
            set({ loops: on })
          }}
        />
        {loops ? (
          <div className="ao-pair">
            <Entry
              says="Rounds at most"
              value={count}
              onChange={(text) => {
                set({ count: text })
              }}
            />
            <Entry
              says="Stop below a move of"
              value={change}
              onChange={(text) => {
                set({ change: text })
              }}
            />
          </div>
        ) : null}
        <Entry
          says="Random seed"
          value={draft.seed}
          onChange={(seed) => {
            set({ seed })
          }}
        />
        <p className="ao-quiet">
          Use the same whole number from 0 to 4,294,967,295 to repeat random values here. Excel draws its own values.
        </p>
        <Chosen
          says="Character set for CHAR and CODE"
          value={draft.characterSet}
          options={letterSets}
          onChoose={(next) => {
            set({ characterSet: next })
          }}
        />
        <Chosen
          says="Currency for DOLLAR and VALUE"
          value={draft.currencyRegion}
          options={regions}
          onChoose={(currencyRegion) => {
            set({ currencyRegion })
          }}
        />
        <p className="ao-quiet">Excel uses its own regional settings when recalculating.</p>
        <Entry
          says="Time zone of today and now"
          value={zone}
          hint="Asia/Singapore"
          onChange={(text) => {
            set({ zone: text })
          }}
        />
        <Chosen
          says="In Excel, calculate"
          value={mode}
          options={whenExcel}
          onChoose={(next) => {
            set({ mode: next })
          }}
        />
        <p className="ao-quiet">Here every result is always kept up to date</p>
      </div>
    </Question>
  )
}
