import type { ReactNode } from 'react'
import { MenuAt, usePart, useRead } from '@office/draw/editor'
import type { DocView } from './doc-view.ts'
import { itemsFor } from './menu-choices.ts'

const titles = { text: 'Text', picture: 'Picture' } as const
export function ContextMenus({ view }: { readonly view: DocView }): ReactNode {
  const menu = usePart(view.followers, 'state', () => view.menu), items = useRead(view.host, () => (menu === undefined ? [] : itemsFor(view, menu)))
  return menu === undefined ? null : <MenuAt key={`${menu.of} ${menu.x} ${menu.y}`} says={titles[menu.of]} x={menu.x} y={menu.y} items={items} onClose={() => { if (view.menu === menu) view.openMenu(undefined) }} />
}
