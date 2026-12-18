import type { ReactNode } from 'react'
import { useOffice } from '../hooks/use-office.ts'

const names = { spreadsheet: 'Spreadsheet', deck: 'Deck', document: 'Document' } as const
export interface ArtifactCardProps { readonly id: string; readonly kind: keyof typeof names; readonly title: string; readonly place?: string; readonly says?: string }
export function ArtifactCard({ id, kind, title, place, says }: ArtifactCardProps): ReactNode {
  const office = useOffice()
  return <button type="button" className="ao ao-card" onClick={() => { office.open(id, place) }}><i className="ao-card-kind" data-kind={kind} aria-hidden="true" /><span><b>{title}</b><small>{says ?? (place === undefined ? names[kind] : `${names[kind]}, ${place}`)}</small></span></button>
}
