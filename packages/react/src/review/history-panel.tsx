import { useState, type ReactNode } from 'react'
import { Icon, Menu, Panel, Press, type MenuItem } from '@office/draw/editor'
import type { PastChange } from '../connection/papers.ts'
import { Loads, Wrong } from '../controls/loads.tsx'
import { Sure } from '../controls/sure.tsx'
import { agoFrom, dayOf, timeOf, useNow } from '../hooks/moment.ts'
import { screenAt } from '../hooks/use-address.ts'
import { useConnection, useOffice } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'
import { Compare } from './compare.tsx'
import { grouped, isByAgent, wordsOf, type HistoryGroup } from './history-groups.ts'

interface Shown { readonly id: string; readonly revision: number; readonly mayChange: boolean; readonly onGoTo: (place: string) => void; readonly onClose: () => void }
interface Comparing { readonly from: number; readonly to: number | undefined; readonly title: string }
export function HistoryPanel({ id, revision, mayChange, onGoTo, onClose }: Shown): ReactNode {
  const { papers, follow, say } = useConnection(), source = papers.history.of(id), office = useOffice(), work = useWork(), now = useNow()
  const [comparing, setComparing] = useState<Comparing | undefined>(undefined), [open, setOpen] = useState<string | undefined>(undefined), [back, setBack] = useState<number | undefined>(undefined)
  if (comparing !== undefined) return <Compare id={id} {...comparing} onGoTo={onGoTo} onBack={() => { setComparing(undefined) }} onClose={onClose} />
  const takeBack = (of: readonly string[], what: string): void => { work.run(async () => { const done = await papers.undo(of); follow(done, () => { if (done.review !== undefined) office.show(screenAt(done.review).screen); say(done.review === undefined ? `Took back: ${what}` : 'Others have changed some of it since. Decide what goes back') }); await source.refresh() }) }
  const versions = (group: HistoryGroup): readonly MenuItem[] => [
    { says: 'See what changed', onPress: () => { setComparing({ from: group.from, to: group.to, title: `${group.by}, ${agoFrom(group.at, now)}` }) } },
    { says: 'Compare with the current version', off: group.to === revision, onPress: () => { setComparing({ from: group.to, to: undefined, title: `Version ${group.to} and the current one` }) } },
    ...mayChange ? [
      { says: group.request === undefined ? 'Take this back' : 'Take back everything this request did', icon: 'undo' as const, lineAbove: true, onPress: () => { takeBack(group.request === undefined ? group.changes.map((c) => c.id) : [group.request], group.says) } },
      { says: 'Go back to this version', icon: 'history' as const, off: group.to === revision, onPress: () => { setBack(group.to) } },
    ] : [],
  ]
  return <Panel title="History" onClose={onClose}>
    <Wrong failure={work.failure} />
    <Loads from={source} says="Getting the history">{(changes) => {
      const groups = grouped(changes), behind = (changes[0]?.revision ?? 0) < revision
      return <>
        {behind ? <div className="ao-panel-part"><Press says="Show what happened since" look="plain" onPress={() => { void source.refresh() }} /></div> : null}
        {groups.length === 0 ? <p className="ao-empty">No changes yet</p> : <ol className="ao-history">{groups.map((group, at) => {
          const day = dayOf(group.at, now), before = groups[at - 1], newDay = before === undefined || dayOf(before.at, now) !== day, byAgent = isByAgent(group.via)
          return <li key={group.key}>
            {newDay ? <h3>{day}</h3> : null}
            <div className="ao-change">
              <button type="button" className="ao-change-main" aria-expanded={open === group.key} onClick={() => { setOpen(open === group.key ? undefined : group.key) }}><span>{group.says}</span><small>{byAgent ? <Icon name="robot" /> : null}{byAgent ? `An agent for ${group.by}` : group.by}, {timeOf(group.at)}{group.to === revision ? ', current' : ''}</small></button>
              <Menu says={`More for ${group.says}`} icon="more" items={versions(group)} />
            </div>
            {open === group.key ? <ul className="ao-change-parts">{group.changes.map((change) => <Part key={change.id} change={change} mayChange={mayChange} off={work.busy} onBack={() => { takeBack([change.id], wordsOf(change.says)) }} />)}</ul> : null}
          </li>
        })}</ol>}
      </>
    }}</Loads>
    {back === undefined ? null : <Sure title={`Go back to version ${back}?`} go="Go back" onYes={async () => { follow(await papers.restore(id, back, revision), () => { say(`This is version ${back} again`) }); await source.refresh() }} onLeave={() => { setBack(undefined) }}><p>Everything after it is taken back, as one new change. Nothing is lost: you can take that back too.</p></Sure>}
  </Panel>
}
function Part({ change, mayChange, off, onBack }: { readonly change: PastChange; readonly mayChange: boolean; readonly off: boolean; readonly onBack: () => void }): ReactNode {
  return <li><span>{wordsOf(change.says)}</span>{mayChange ? <Press says="Take back" off={off} onPress={onBack} /> : null}</li>
}
