import type { EditorKind } from '../connection/library.ts'
import { kindNames } from '../controls/kind-names.ts'
import { PreviewTag } from '../controls/preview.tsx'
import type { ReactNode } from 'react'
import { useOffice } from '../hooks/use-office.ts'

export interface ArtifactCardProps {
  readonly id: string
  readonly kind: EditorKind
  readonly title: string
  readonly place?: string
  readonly says?: string
}
export function ArtifactCard({ id, kind, title, place, says }: ArtifactCardProps): ReactNode {
  const office = useOffice(),
    description = kindNames[kind]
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
      <PreviewTag kind={kind} />
    </button>
  )
}
