import { useState, type ReactNode } from 'react'
import type { RawEdit } from '@office/core'
import { Press, usePart, useRead } from '@office/draw/editor'
import { columnLetters, quotedSheet } from '../model/address.ts'
import type { SheetId } from '../model/ids.ts'
import type { Begun, SheetView } from './sheet-view.ts'
import { oneCell, type Spot } from './states/choosing.ts'

export interface Open {
  readonly view: SheetView
}
export function useBegun(initialView: SheetView): Begun {
  const [begun] = useState(() => initialView.begun)
  return begun
}
export function useEditAsOpened(initialView: SheetView): (edits: readonly RawEdit[], says: string) => boolean {
  const [begun, setBegun] = useState(() => initialView.begun)
  return (edits, says) => {
    setBegun(initialView.begun)
    return initialView.edit(edits, says, begun)
  }
}
export function isStill(view: SheetView, says: string, was: string, now = ''): boolean {
  if (was === now) return true
  view.refuse(
    says,
    now === ''
      ? 'Somebody took this text out while you wrote. Save again to put yours in'
      : `Somebody changed this while you wrote. It now says: ${now}. Save again to put yours in its place`,
  )
  return false
}
export function Jump({
  view,
  sheet,
  at,
  says,
  shown,
  here,
}: Open & {
  readonly sheet: SheetId
  readonly at: Spot
  readonly says: string
  readonly shown?: string
  readonly here?: string | undefined
}): ReactNode {
  const on = useRead(view.host, () => {
      const { id, name } = view.sheetOf(sheet)
      return { id, name }
    }),
    shownNow = usePart(view.followers, 'state', () => view.sheet.id),
    address = here ?? `${on.id === shownNow ? '' : `${quotedSheet(on.name)}!`}${columnLetters(at.column)}${at.row}`
  return (
    <button
      type="button"
      className="ao-jump"
      onClick={() => {
        view.goTo(sheet, oneCell(at).picks[0])
      }}
    >
      <b>{address}</b>
      <span>{says}</span>
      {shown === undefined ? null : <em>{shown}</em>}
    </button>
  )
}

export const close = (view: Open['view']): void => {
  view.openDialog(undefined)
}
export const cancel = (view: Open['view']): ReactNode => (
  <Press
    says="Cancel"
    look="plain"
    onPress={() => {
      close(view)
    }}
  />
)
