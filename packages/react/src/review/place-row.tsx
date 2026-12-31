import { useState, type ReactNode } from 'react'
import { Icon, Press, Said } from '@office/draw/editor'
import type { ReviewPlace, Shown, Side } from '../connection/review-places.ts'
import { useMoments } from '../hooks/moment.ts'
import { ValueOf } from './change-value.tsx'
import { HeldPlaces } from './held-places.tsx'

const sides: Readonly<Record<Side, string>> = { main: 'In the file now', draft: 'In the draft', both: 'Both together' }

interface Row {
  readonly one: ReviewPlace
  readonly picked: boolean
  readonly off: boolean
  readonly isOver: boolean
  readonly onPick: () => void
  readonly onChoose: (side: Side) => void
  readonly of: string
  readonly onOpen: (place: string) => void
}
export function PlaceRow({ one, picked, off, isOver, onPick, onChoose, of, onOpen }: Row): ReactNode {
  const moments = useMoments(),
    { place, why, both, before, main, draft, merged, changedBy, changedAt, decided, items, held } = one,
    [showsAll, setShowsAll] = useState(false),
    leavesOut = items.every(({ choices }) => !choices.includes('draft')),
    says: Readonly<Record<Side, Shown | undefined>> = { main, draft, both: merged }
  const side = (which: Side): ReactNode => (
    <button
      type="button"
      className="ao-side"
      aria-pressed={one.choice === which}
      disabled={off || isOver}
      onClick={() => {
        onChoose(which)
      }}
    >
      <small>
        {sides[which]}
        {one.choice === undefined && one.suggests === which ? (
          <Said kind="good">{one.suggestedBy ?? 'The agent'} suggests this</Said>
        ) : null}
      </small>
      <ValueOf cell={says[which]?.cell} text={says[which]?.text} />
    </button>
  )
  return (
    <li data-decided={decided ? 'yes' : undefined}>
      <header>
        {isOver ? null : <input type="checkbox" checked={picked} aria-label={`Choose ${place}`} onChange={onPick} />}
        {held === undefined ? (
          <button
            type="button"
            className="ao-place"
            onClick={() => {
              onOpen(place)
            }}
          >
            {place}
          </button>
        ) : (
          <b>{held.places.toLocaleString('en')} more places</b>
        )}
        <span>{why.join('. ')}</span>
        {changedBy === undefined ? null : (
          <small>
            Changed in the file by {changedBy}
            {changedAt === undefined ? '' : `, ${moments.ago(changedAt)}`}
          </small>
        )}
      </header>
      <div className="ao-three">
        {before === undefined ? null : <Fixed says="When the draft began" shown={before} />}
        {both ? (
          <>
            {side('main')}
            {side('draft')}
            {items.some(({ choices }) => choices.includes('both')) ? side('both') : null}
          </>
        ) : (
          <>
            {main === undefined ? null : <Fixed says="In the file now" shown={main} />}
            {draft === undefined ? null : <Fixed says="In the draft" shown={draft} />}
            {merged === undefined ? null : <Fixed says="After the merge" shown={merged} />}
            {held === undefined ? null : (
              <Press
                says={showsAll ? 'Show less' : `Show all ${held.places.toLocaleString('en')}`}
                look="plain"
                onPress={() => {
                  setShowsAll(!showsAll)
                }}
              />
            )}
            {isOver ? null : (
              <Press
                says={
                  decided
                    ? one.decidedByAgent
                      ? 'The agent has looked at this'
                      : 'You have looked at this'
                    : leavesOut
                      ? 'I have looked, go on without this change'
                      : 'I have looked, go on with the draft'
                }
                look="plain"
                on={decided}
                off={off}
                onPress={() => {
                  onChoose('draft')
                }}
              />
            )}
          </>
        )}
      </div>
      {held !== undefined && showsAll ? <HeldPlaces of={`${of} ${held.item}`} onOpen={onOpen} /> : null}
      {one.decidedBy !== undefined ? (
        <p className="ao-hint ao-reason">
          {one.decidedByAgent ? <Icon name="robot" /> : null}Decided by {one.decidedBy}
          {one.decidedWhy === undefined ? '' : `: ${one.decidedWhy}`}
          {decided ? '' : `. Still open: ${one.stillOpen.join('. ')}`}
        </p>
      ) : one.suggestsWhy === undefined ? null : (
        <p className="ao-hint ao-reason">
          {one.suggestedBy ?? 'The agent'}
          {one.cannotTell ? ' cannot tell' : ''}: {one.suggestsWhy}
        </p>
      )}
    </li>
  )
}
function Fixed({ says, shown }: { readonly says: string; readonly shown: Shown }): ReactNode {
  return (
    <div className="ao-side" data-fixed="yes">
      <small>{says}</small>
      <ValueOf cell={shown.cell} text={shown.text} />
    </div>
  )
}
