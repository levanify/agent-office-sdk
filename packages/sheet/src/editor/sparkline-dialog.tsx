import { Chosen, Entry, Press, Question, Tick } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { loadFormula, writeFormula } from '../calculator/formula-text.ts'
import { readSpot } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { plainColour } from '../model/plain-colour.ts'
import { addressOfBox } from './command-edits.ts'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { setSparkline, type SparkChoices } from './raw-edits.ts'
import { boxOfPick, currentPick } from './states/choosing.ts'

export function SparklineDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view), [initial] = useState(() => {
    const { sheet, book } = view, { row, column } = view.state.choice.active
    const line = sheet.parts.sparklines.find((s) => {
      const at = boxIn(sheet, s.at)
      return at?.fromRow === row && at.fromColumn === column
    })
    const source = line === undefined ? '' : writeFormula(loadFormula(line.source), { book, sheet, row, column })
    return {
      target: addressOfBox(view, boxOfPick(currentPick(view.state.choice))), source, kind: line?.kind === 'stacked' ? 'winLoss' : line?.kind ?? 'line',
      empty: line?.empty ?? 'gap', shared: line?.group !== undefined, markers: line?.markers === true, axis: line?.axis === true,
      colour: plainColour(line?.colour, book.theme) ?? '#376092',
    } as const
  })
  const [source, setSource] = useState(initial.source), [target, setTarget] = useState(initial.target)
  const [kind, setKind] = useState<SparkChoices['kind']>(initial.kind), [empty, setEmpty] = useState<SparkChoices['empty']>(initial.empty)
  const [markers, setMarkers] = useState(initial.markers), [axis, setAxis] = useState(initial.axis), [shared, setShared] = useState(initial.shared)
  const [colour, setColour] = useState(initial.colour)
  const close = (): void => { view.openDialog(undefined) }
  const go = (remove: boolean): void => {
    const here = (address: string): string => {
      const at = readSpot(address.trim())
      return at?.box !== undefined && at.sheet === undefined ? addressOfBox(view, at.box) : address.trim()
    }
    const options = { kind, empty: kind !== 'line' && empty === 'span' ? 'gap' : empty, markers: kind === 'line' && markers, colour, axis, shared } as const
    if (edit([setSparkline(here(target), remove ? null : here(source), options)], remove ? 'Remove sparklines' : 'Set sparklines')) close()
  }
  return <Question title="Sparklines" onLeave={close} buttons={<>
    <Press says="Cancel" look="plain" onPress={close} />
    {initial.source === '' ? null : <Press says="Remove" onPress={() => { go(true) }} />}
    <Press says="Apply sparklines" look="main" off={source.trim() === '' || target.trim() === ''} onPress={() => { go(false) }} />
  </>}>
    <Entry says="Source data" value={source} onChange={setSource} />
    <Entry says="Destination cells" value={target} onChange={setTarget} />
    <p>Choose one cell per source row or column. For example, plot A2:D8 in E2:E8.</p>
    <div className="ao-pair">
      <Chosen says="Trend" value={kind} options={[{ value: 'line', says: 'Line' }, { value: 'column', says: 'Column' }, { value: 'winLoss', says: 'Win or loss' }]} onChoose={setKind} />
      <Chosen says="Empty cells" value={kind !== 'line' && empty === 'span' ? 'gap' : empty} options={[{ value: 'gap', says: 'Gaps' }, { value: 'zero', says: 'Zero' }, ...kind === 'line' ? [{ value: 'span' as const, says: 'Connect points' }] : []]} onChoose={setEmpty} />
    </div>
    <label className="ao-field">Line or bar colour<input type="color" value={colour} onChange={(event) => { setColour(event.currentTarget.value) }} /></label>
    <Tick says="Use the same scale" on={shared} onTurn={setShared} />
    <Tick says="Show zero axis" on={axis} onTurn={setAxis} />
    {kind === 'line' ? <Tick says="Show markers" on={markers} onTurn={setMarkers} /> : null}
  </Question>
}
