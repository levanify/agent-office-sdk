import { fileFormats, type ArtifactKind } from '@office/core'
import type { ReactNode } from 'react'
import { useOffice } from '../hooks/use-office.ts'

export interface ArtifactCardProps {
  readonly id: string
  readonly kind: ArtifactKind
  readonly title: string
  readonly place?: string
  readonly says?: string
}
export function ArtifactCard({ id, kind, title, place, says }: ArtifactCardProps): ReactNode {
  const office = useOffice(),
    description = kind === 'board' ? 'Board' : fileFormats[kind].title
  return (
    <button
      type="button"
      className="ao ao-card"
      onClick={() => {
        office.open(id, place)
      }}
    >
      <i className="ao-card-kind" data-kind={kind} aria-hidden="true" />
      <span>
        <b>{title}</b>
        <small>{says ?? (place === undefined ? description : `${description}, ${place}`)}</small>
      </span>
    </button>
  )
}
