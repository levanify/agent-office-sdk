import { useState, type KeyboardEvent, type ReactNode } from 'react'
import { Chosen, Empty, Entry, IconPress, Press, Tick, usePart, usePartOfFile } from '@office/draw/editor'
import { findIn, matchFrom, mostMatches, replacing, type Match, type Matches, type Wanted } from './finding.ts'
import { Jump, type Open } from './panel-fields.tsx'
import { replaceText } from './raw-edits.ts'
import { slowly } from './slowly.ts'
import { oneCell } from './states/choosing.ts'

const most = 200
interface Found extends Matches { readonly wanted: Wanted; readonly where: 'sheet' | 'book'; readonly version: number }
export function FindPanel({ view }: Open): ReactNode {
  const may = usePart(view.followers, 'state', () => view.canEdit), version = usePartOfFile(view.host, (v) => v.version), [wanted, setWanted] = useState<Wanted>({ text: '', inside: 'typed', sameCase: false, wholeCell: false }), [by, setBy] = useState(''), [where, setWhere] = useState<'sheet' | 'book'>('sheet'), [found, setFound] = useState<Found>(), [index, setIndex] = useState(0), [said, setSaid] = useState<string>()
  const go = (match: Match | undefined): void => { if (match !== undefined) view.goTo(match.sheet, oneCell(match.at).picks[0]) }
  const search = (then: (found: Found) => void): void => { const { version } = view.host.view(); if (wanted.text !== '') slowly(view.lifetime, findIn(view.book, where === 'sheet' ? [view.sheet] : view.book.sheets.filter((s) => s.visibility === 'visible'), wanted), (matches) => { const next = { ...matches, wanted, where, version }; setFound(next); then(next) }) }
  const step = (way: 1 | -1): void => {
    if (found?.wanted !== wanted || found.where !== where || found.version !== version) { setSaid(undefined); search((next) => { const first = matchFrom(next.list, view.book.sheets.map((s) => s.id), { sheet: view.sheet.id, at: view.state.choice.active }, way); setIndex(first); go(next.list[first]) }); return }
    if (found.list.length === 0) return
    const next = (index + way + found.list.length) % found.list.length
    setIndex(next)
    go(found.list[next])
  }
  const swap = (all: boolean): void => {
    const { shape } = view.begun
    search((now) => {
      if (all && now.count > mostMatches && !wanted.wholeCell) {
        const places = where === 'sheet' ? { in: [view.sheet.name] } : {}
        if (view.edit([replaceText({ find: wanted.text, replacement: by, matchCase: wanted.sameCase, formulas: 'change', ...places })], `Replace ${wanted.text}`)) { setSaid('Replaced everywhere in texts and formulas. Numbers stay as they are'); search((after) => { setIndex(0); go(after.list[0]) }) }
        return
      }
      const { active } = view.state.choice, sheet = view.sheet.id, one = now.list.find((m) => m.sheet === sheet && m.at.row === active.row && m.at.column === active.column), edits = replacing(view.book, all ? now.list : one === undefined ? [] : [one], wanted, by)
      if (!all && one === undefined && now.list.length > 0) { const next = matchFrom(now.list, view.book.sheets.map((s) => s.id), { sheet, at: active }, 1); setIndex(next); go(now.list[next]); setSaid('Press Replace again to change this cell'); return }
      if (edits.length === 0) { setSaid('Nothing to replace. Results of formulas are not typed text'); return }
      if (view.edit(edits, all ? `Replace ${wanted.text}` : 'Replace in one cell', { shape })) { setSaid(`${edits.length} ${edits.length === 1 ? 'cell' : 'cells'} replaced`); search((after) => { const next = after.list.findIndex((m) => m.sheet === sheet && (m.at.row > active.row || m.at.row === active.row && m.at.column > active.column)); setIndex(Math.max(0, next)); if (!all) go(after.list[Math.max(0, next)]) }) }
    })
  }
  const keys = (event: KeyboardEvent<HTMLDivElement>): void => { if (event.key === 'Enter' && event.target instanceof HTMLInputElement && event.target.type === 'text') { event.preventDefault(); step(event.shiftKey ? -1 : 1) } }
  const current = found?.wanted === wanted && found.where === where ? found : undefined, counted = (n: number): string => new Intl.NumberFormat('en').format(n)
  return <>
    <div className="ao-panel-part" onKeyDown={keys}>
      <Entry says="Find" value={wanted.text} onChange={(text) => { setWanted({ ...wanted, text }) }} /><Entry says="Replace with" value={by} onChange={setBy} />
      <div className="ao-pair"><Chosen says="Where" value={where} options={[{ value: 'sheet', says: 'This sheet' }, { value: 'book', says: 'Every sheet' }]} onChoose={setWhere} /><Chosen says="Look in" value={wanted.inside} options={[{ value: 'typed', says: 'What was typed' }, { value: 'shown', says: 'What is shown' }]} onChoose={(inside) => { setWanted({ ...wanted, inside }) }} /></div>
      <div><Tick says="Match capital letters" on={wanted.sameCase} onTurn={(sameCase) => { setWanted({ ...wanted, sameCase }) }} /><Tick says="Match the whole cell" on={wanted.wholeCell} onTurn={(wholeCell) => { setWanted({ ...wanted, wholeCell }) }} /></div>
      <div className="ao-row"><Press says="Find" look="main" off={wanted.text === ''} onPress={() => { step(1) }} /><IconPress says="The one before" icon="left" off={current === undefined} onPress={() => { step(-1) }} /><IconPress says="The next one" icon="right" off={current === undefined} onPress={() => { step(1) }} /><span className="ao-quiet" role="status">{current === undefined ? '' : current.count === 0 ? 'Not found' : `${counted(Math.min(index + 1, current.count))} of ${counted(current.count)}`}</span></div>
      <div className="ao-row"><Press says="Replace" look="plain" off={!may || wanted.text === '' || wanted.inside === 'shown'} onPress={() => { swap(false) }} /><Press says="Replace all" look="plain" off={!may || wanted.text === '' || wanted.inside === 'shown'} onPress={() => { swap(true) }} /></div>
      {said === undefined ? null : <p className="ao-quiet" role="status">{said}</p>}{wanted.inside === 'shown' ? <p className="ao-quiet">Only what was typed can be replaced</p> : null}
    </div>
    <div className="ao-panel-part">{current !== undefined && current.version !== version ? <p className="ao-quiet">The file has changed since. Press Enter to find again</p> : null}{current === undefined ? <Empty>Press Enter to find</Empty> : <div className="ao-list">{current.list.slice(0, most).map((m) => <Jump key={`${m.sheet} ${m.at.row} ${m.at.column}`} view={view} sheet={m.sheet} at={m.at} says={m.typed} {...(m.typed === m.shown ? {} : { shown: m.shown })} />)}</div>}
      {current !== undefined && current.count > most ? <p className="ao-quiet">These are the first {most}.{current.count > mostMatches && wanted.wholeCell ? ` Replace all changes ${counted(mostMatches)} at a time` : ''}</p> : null}</div>
  </>
}
