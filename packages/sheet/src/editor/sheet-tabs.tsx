import type { KeyboardEvent, ReactNode } from 'react'
import { IconPress, Menu, takeKeys, usePart, useRead } from '@office/draw/editor'
import { useBegun } from './panel-fields.tsx'
import { moveSheet, renameSheet } from './raw-edits.ts'
import type { SheetId } from '../model/ids.ts'
import { addTab } from './new-sheet.ts'
import type { SheetReader } from '../model/workbook.ts'
import type { SheetView } from './sheet-view.ts'

interface Open {
  readonly view: SheetView
}
interface TabShown {
  readonly id: SheetId
  readonly name: string
  readonly visibility: SheetReader['visibility']
  readonly colour: string | undefined
}
const tabName = (sheet: TabShown): string => (sheet.visibility === 'visible' ? sheet.name : `${sheet.name} (hidden)`)
function NameField({ view, sheet }: Open & { readonly sheet: TabShown }): ReactNode {
  const { since } = useBegun(view),
    save = (name: string): void => {
      if (view.renaming !== sheet.id) return
      view.rename(undefined)
      if (name.trim() !== '' && name.trim() !== sheet.name)
        view.edit([renameSheet(sheet.name, name.trim())], 'Rename a sheet', { since })
    }
  const press = (event: KeyboardEvent<HTMLInputElement>): void => {
    if (event.key === 'Enter') {
      event.preventDefault()
      save(event.currentTarget.value)
    }
    if (event.key === 'Escape') {
      event.preventDefault()
      view.rename(undefined)
    }
  }
  return (
    <input
      ref={(element) => {
        takeKeys(element ?? undefined)
        element?.select()
      }}
      className="ao-tab-name"
      aria-label="Name of this sheet"
      maxLength={31}
      size={Math.max(4, sheet.name.length)}
      defaultValue={sheet.name}
      onKeyDown={press}
      onBlur={(event) => {
        save(event.currentTarget.value)
      }}
    />
  )
}
function Tab({ view, sheet, chosen }: Open & { readonly sheet: TabShown; readonly chosen: boolean }): ReactNode {
  const renaming = usePart(view.followers, 'state', () => view.renaming === sheet.id),
    canEdit = usePart(view.followers, 'state', () => view.canEdit),
    { colour } = sheet
  const drop = (name: string): void => {
    const position = view.book.sheets.findIndex((s) => s.id === sheet.id) + 1
    if (name !== sheet.name && view.book.sheetNamed(name) !== undefined)
      view.edit([moveSheet(name, position)], 'Move a sheet')
  }
  if (renaming) return <NameField view={view} sheet={sheet} />
  return (
    <button
      type="button"
      role="tab"
      aria-selected={chosen}
      className="ao-tab"
      draggable={canEdit}
      style={colour === undefined ? undefined : { boxShadow: `inset 0 -3px ${colour}` }}
      onMouseDown={(event) => {
        if (event.button === 0 && !view.canEdit) event.preventDefault()
      }}
      onClick={() => {
        view.showSheet(sheet.id)
        view.takeKeys()
      }}
      onDoubleClick={() => {
        if (view.canEdit) view.rename(sheet.id)
      }}
      onDragStart={(event) => {
        event.dataTransfer.setData('application/x-ao-tab', sheet.name)
        event.dataTransfer.effectAllowed = 'move'
      }}
      onDragOver={(event) => {
        if (event.dataTransfer.types.includes('application/x-ao-tab')) event.preventDefault()
      }}
      onDrop={(event) => {
        event.preventDefault()
        drop(event.dataTransfer.getData('application/x-ao-tab'))
      }}
      onContextMenu={(event) => {
        event.preventDefault()
        view.showSheet(sheet.id)
        view.openMenu({ of: 'tab', id: sheet.id, x: event.clientX, y: event.clientY })
      }}
    >
      {tabName(sheet)}
    </button>
  )
}
export function SheetTabs({ view }: Open): ReactNode {
  const { sheet, canEdit } = usePart(view.followers, 'state', () => view.look)
  const sheets = useRead(view.host, ({ reader }) =>
    reader.sheets.map(
      ({
        id,
        name,
        visibility,
        parts: {
          view: { tabColour },
        },
      }): TabShown => ({
        id,
        name,
        visibility,
        colour: tabColour === undefined ? undefined : view.measured().metrics.looks.colour(tabColour),
      }),
    ),
  )
  return (
    <div data-round="bar" className="ao-tabs">
      <Menu
        says="All sheets"
        icon="menu"
        items={sheets
          .filter((s) => s.visibility !== 'veryHidden')
          .map((s) => ({
            says: tabName(s),
            on: s.id === sheet,
            onPress: () => {
              if (s.visibility === 'hidden')
                view.edit([{ edit: 'setSheetView', sheet: s.name, hidden: false }], 'Show a sheet')
              view.showSheet(s.id)
            },
          }))}
      />
      {canEdit ? (
        <IconPress
          says="Add a sheet"
          icon="plus"
          onPress={() => {
            addTab(view)
          }}
        />
      ) : null}
      <div className="ao-tab-list" role="tablist" aria-label="Sheets">
        {sheets
          .filter((s) => s.visibility === 'visible' || s.id === sheet)
          .map((s) => (
            <Tab key={s.id} view={view} sheet={s} chosen={s.id === sheet} />
          ))}
      </div>
    </div>
  )
}
