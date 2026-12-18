import { useState, type ReactNode } from 'react'
import { Press, Said } from '@office/draw/editor'
import type { Draft } from '../connection/papers.ts'
import type { ReviewPlace, Shown, Side } from '../connection/review-places.ts'
import { Loads, Nothing, Wrong } from '../controls/loads.tsx'
import { Sure } from '../controls/sure.tsx'
import { agoFrom, useNow } from '../hooks/moment.ts'
import { useConnection, useOffice } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'
import { ValueOf } from './change-value.tsx'

const sides: Readonly<Record<Side, string>> = { main: 'In the file now', draft: 'In the draft' }

export function DraftScreen({ file, draft }: { readonly file: string; readonly draft: string }): ReactNode {
  const { papers } = useConnection(), source = papers.draft.of(`${file} ${draft}`)
  return <section className="ao-page ao-wide" aria-label="Review a draft"><Loads from={source} says="Getting the draft" lines={8}>{(shown) => <Review file={file} shown={shown} onChanged={source.refresh} />}</Loads></section>
}
function Review({ file, shown, onChanged }: { readonly file: string; readonly shown: Draft; readonly onChanged: () => Promise<void> }): ReactNode {
  const { papers, say, follow } = useConnection(), office = useOffice(), work = useWork(), [picked, setPicked] = useState<ReadonlySet<string>>(new Set()), [closing, setClosing] = useState(false)
  const { places } = shown, title = shown.title ?? 'this file', left = places.filter((one) => !one.decided), chosen = places.filter((one) => picked.has(one.place)), suggested = left.filter((one) => one.suggests !== undefined)
  const choose = (which: readonly ReviewPlace[], sideOf: (one: ReviewPlace) => Side | undefined): void => {
    work.run(async () => {
      for (const one of which) { const side = sideOf(one); if (side !== undefined) for (const { item, choices } of one.items) await papers.decide(shown.id, item, choices.includes(side) ? side : choices[0] ?? side) }
      setPicked(new Set())
      await onChanged()
    })
  }
  const merge = (): void => {
    work.run(async () => {
      const done = await papers.merge(file, shown.id, shown.revision, false)
      if (done.status !== 'needs_review') follow(done, () => { say('The draft is in the file now'); office.open(file) }); else { say('There is more to look at before the draft can go in'); await onChanged() }
    })
  }
  const toDecide = places.length === 0 ? 'Nothing clashes. The draft can go in as it is.' : left.length === 0 ? 'Every place is decided. The draft can go in.' : `${left.length === 1 ? 'One place needs' : `${left.length} places need`} a decision before the draft can go in.`
  return <>
    <header className="ao-page-head"><div><h1>Draft for {title}</h1><p>{toDecide}</p></div>
      <div className="ao-page-buttons"><Press says="Open the file" look="plain" onPress={() => { office.open(file) }} /><Press says="Close the draft" look="plain" off={work.busy} onPress={() => { setClosing(true) }} /><Press says="Put the draft in" look="main" off={work.busy || left.length > 0} onPress={merge} /></div></header>
    <Wrong failure={work.failure} />
    {places.length === 0 ? <Nothing title="No clashes" /> : <>
      <div className="ao-chosen"><label className="ao-check"><input type="checkbox" checked={chosen.length === places.length} onChange={() => { setPicked(new Set(chosen.length === places.length ? [] : places.map((one) => one.place))) }} /><span>{chosen.length === 0 ? 'Choose several' : `${chosen.length} chosen`}</span></label>
        {chosen.length === 0 ? null : <><Press says="Keep what is in the file" look="plain" off={work.busy} onPress={() => { choose(chosen.filter((one) => one.both), () => 'main') }} /><Press says="Take the draft" look="plain" off={work.busy} onPress={() => { choose(chosen, () => 'draft') }} /></>}
        {suggested.length === 0 ? null : <Press says={`Take the agent's suggestion for ${suggested.length === 1 ? 'one place' : `${suggested.length} places`}`} icon="robot" look="plain" off={work.busy} onPress={() => { choose(suggested, (one) => one.suggests) }} />}</div>
      <ul className="ao-clashes">{places.map((one) => <PlaceRow key={one.place} one={one} picked={picked.has(one.place)} off={work.busy} onPick={() => { setPicked(new Set(picked.has(one.place) ? [...picked].filter((place) => place !== one.place) : [...picked, one.place])) }} onChoose={(side) => { choose([one], () => side) }} onOpen={() => { office.open(file, one.place) }} />)}</ul>
    </>}
    {closing ? <Sure title="Close this draft?" go="Close the draft" danger onYes={async () => { await papers.merge(file, shown.id, shown.revision, true); say('The draft is closed, and the file stays as it is'); office.open(file) }} onLeave={() => { setClosing(false) }}><p>Nothing of it goes into the file.</p></Sure> : null}
  </>
}
interface Row { readonly one: ReviewPlace; readonly picked: boolean; readonly off: boolean; readonly onPick: () => void; readonly onChoose: (side: Side) => void; readonly onOpen: () => void }
function PlaceRow({ one, picked, off, onPick, onChoose, onOpen }: Row): ReactNode {
  const now = useNow(), { place, why, both, before, main, draft, merged, changedBy, changedAt, decided, items } = one, leavesOut = items.every(({ choices }) => !choices.includes('draft'))
  const side = (which: Side): ReactNode => <button type="button" className="ao-side" aria-pressed={one.choice === which} disabled={off} onClick={() => { onChoose(which) }}><small>{sides[which]}{one.suggests === which ? <Said kind="good">{one.suggestedBy ?? 'The agent'} suggests this</Said> : null}</small><ValueOf cell={one[which]?.cell} text={one[which]?.text} /></button>
  return <li data-decided={decided ? 'yes' : undefined}>
    <header><input type="checkbox" checked={picked} aria-label={`Choose ${place}`} onChange={onPick} /><button type="button" className="ao-place" onClick={onOpen}>{place}</button><span>{why.join('. ')}</span>{changedBy === undefined ? null : <small>Changed in the file by {changedBy}{changedAt === undefined ? '' : `, ${agoFrom(changedAt, now)}`}</small>}</header>
    <div className="ao-three">{before === undefined ? null : <Fixed says="When the draft began" shown={before} />}{both ? <>{side('main')}{side('draft')}</>
      : <>{main === undefined ? null : <Fixed says="In the file now" shown={main} />}{draft === undefined ? null : <Fixed says="In the draft" shown={draft} />}{merged === undefined ? null : <Fixed says="After the merge" shown={merged} />}<Press says={decided ? 'You have looked at this' : leavesOut ? 'I have looked, go on without this change' : 'I have looked, go on with the draft'} look="plain" on={decided} off={off} onPress={() => { onChoose('draft') }} /></>}</div>
    {one.suggestsWhy === undefined ? null : <p className="ao-hint ao-reason">{one.suggestedBy ?? 'The agent'}: {one.suggestsWhy}</p>}
  </li>
}
function Fixed({ says, shown }: { readonly says: string; readonly shown: Shown }): ReactNode { return <div className="ao-side" data-fixed="yes"><small>{says}</small><ValueOf cell={shown.cell} text={shown.text} /></div> }
