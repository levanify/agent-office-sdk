import { useState, type ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import type { Shown } from '../connection/review-places.ts'
import { Loads } from '../controls/loads.tsx'
import { useConnection } from '../hooks/use-office.ts'
import { ValueOf } from './change-value.tsx'

interface Listed { readonly of: string; readonly onOpen: (place: string) => void }
export function HeldPlaces({ of, onOpen }: Listed): ReactNode {
  return <section className="ao-side-by-side" data-sides="four" aria-label="All places of this question"><div className="ao-heads" aria-hidden="true"><span>Place</span><span>When the draft began</span><span>In the file now</span><span>In the draft</span><span>After the merge</span></div><Page of={of} after="0" onOpen={onOpen} /></section>
}
function Page({ of, after, onOpen }: Listed & { readonly after: string }): ReactNode {
  const { papers } = useConnection(), [goesOn, setGoesOn] = useState(false)
  return <Loads from={papers.held.of(`${of} ${after}`)} says="Getting the places">{({ places, next }) => <>
    <ul>{places.map(({ place, before, main, draft, merged }) => <li key={place}><button type="button" className="ao-place" onClick={() => { onOpen(place) }}>{place}</button><One says="When the draft began" shown={before} /><One says="In the file now" shown={main} /><One says="In the draft" shown={draft} /><One says="After the merge" shown={merged} /></li>)}</ul>
    {next === undefined ? null : goesOn ? <Page of={of} after={next} onOpen={onOpen} /> : <Press says="Show more" look="plain" onPress={() => { setGoesOn(true) }} />}
  </>}</Loads>
}
function One({ says, shown }: { readonly says: string; readonly shown: Shown | undefined }): ReactNode { return <div aria-label={says} role="group">{shown === undefined ? null : <ValueOf cell={shown.cell} text={shown.text} />}</div> }
