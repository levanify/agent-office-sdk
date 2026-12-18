import type { ReactNode } from 'react'
import { MenuAt, usePart, useRead } from '@office/draw/editor'
import { FilterMenu } from './filter-menu.tsx'
import { itemsFor } from './menu-choices.ts'
import type { SheetView } from './sheet-view.ts'

const titles = { cells: 'Cells', rows: 'Rows', columns: 'Columns', tab: 'Sheet', filter: 'Filter', list: 'Choices', drawing: 'Drawing' } as const
export function ContextMenus({ view }: { readonly view: SheetView }): ReactNode {
  const menu = usePart(view.followers, 'state', () => view.menu)
  const items = useRead(view.host, () => (menu === undefined ? [] : itemsFor(view, menu)))
  if (menu === undefined) return null
  const close = (): void => { if (view.menu === menu) view.openMenu(undefined) }
  if (menu.of === 'filter') return <FilterMenu key={menu.id} view={view} menu={menu} onClose={close} />
  return <MenuAt key={`${menu.of} ${menu.x} ${menu.y}`} says={titles[menu.of]} x={menu.x} y={menu.y} items={items} onClose={close} />
}
