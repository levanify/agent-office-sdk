import type { ReactNode } from 'react'
import { MenuAt, usePart, useRead } from '@office/draw/editor'
import type { DeckView } from './deck-view.ts'
import { itemsFor } from './menu-choices.ts'

const titles = { shape: 'Shape', slide: 'Slide', desk: 'Slide', cells: 'Cells', text: 'Text' } as const
export function ContextMenus({ view }: { readonly view: DeckView }): ReactNode {
  const menu = usePart(view.followers, 'state', () => view.menu), items = useRead(view.host, () => (menu === undefined ? [] : itemsFor(view, menu)))
  const close = (): void => { if (view.menu === menu) view.openMenu(undefined) }
  return menu === undefined ? null : <MenuAt key={`${menu.of} ${menu.x} ${menu.y}`} says={titles[menu.of]} x={menu.x} y={menu.y} items={items.map((item) => ({ ...item, onPress: () => { close(); item.onPress() } }))} onClose={close} />
}
