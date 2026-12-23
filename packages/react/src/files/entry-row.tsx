import { useState, type DragEvent, type KeyboardEvent, type MouseEvent, type ReactNode } from 'react'
import { Menu, type MenuItem } from '@office/draw/editor'
import type { Entry } from '../connection/library.ts'
import { KindIcon } from '../controls/kind-icon.tsx'
import { kindInWords, PreviewTag } from '../controls/preview.tsx'
import type { Moments } from '../hooks/moment.ts'
import { LastChanged } from './last-changed.tsx'

interface Row {
  readonly entry: Entry
  readonly moments: Moments
  readonly chosen: boolean
  readonly items: readonly MenuItem[]
  readonly onOpen: () => void
  readonly onNear?: () => void
  readonly onChoose: (how: 'only' | 'also' | 'upTo') => void
  readonly onKey: (event: KeyboardEvent<HTMLElement>) => void
  readonly onCarry: ((event: DragEvent) => void) | undefined
  readonly onDrop: ((event: DragEvent) => void) | undefined
  readonly onDragOver: ((event: DragEvent) => void) | undefined
}
export function EntryRow({
  entry,
  moments,
  chosen,
  items,
  onOpen,
  onNear,
  onChoose,
  onKey,
  onCarry,
  onDrop,
  onDragOver,
}: Row): ReactNode {
  const [isNear, setIsNear] = useState(false),
    near = (): void => {
      setIsNear(true)
    }
  const click = (event: MouseEvent): void => {
    if (event.shiftKey) onChoose('upTo')
    else if (event.metaKey || event.ctrlKey) onChoose('also')
    else onOpen()
  }
  return (
    <li
      className="ao-entry"
      data-chosen={chosen ? 'yes' : undefined}
      draggable={onCarry !== undefined}
      onDragStart={onCarry}
      onDragOver={onDragOver}
      onDrop={onDrop}
      onPointerEnter={near}
      onFocus={near}
      onClick={near}
    >
      <input
        type="checkbox"
        checked={chosen}
        aria-label={`Choose ${entry.title}`}
        onChange={() => {
          onChoose('also')
        }}
      />
      <button
        type="button"
        className="ao-row-name"
        data-row={entry.id}
        aria-description={kindInWords(entry.kind)}
        onClick={click}
        onKeyDown={onKey}
        onPointerEnter={onNear}
        onFocus={onNear}
      >
        <KindIcon kind={entry.kind} />
        <span>{entry.title}</span>
        <PreviewTag kind={entry.kind} unheard />
      </button>
      <LastChanged entry={entry} moments={moments} />
      <Menu says={`More for ${entry.title}`} icon="more" items={isNear ? items : []} />
    </li>
  )
}
