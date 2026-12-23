import { useId, type MouseEvent, type ReactNode } from 'react'
import { Said } from './choice.tsx'
import { Icon, type IconName } from './icon.tsx'

export interface MenuItem {
  readonly says: string
  readonly onPress: () => void
  readonly icon?: IconName
  readonly keys?: string
  readonly off?: boolean
  readonly danger?: boolean
  readonly on?: boolean
  readonly lineAbove?: boolean
  readonly until?: number
  readonly tag?: string | undefined
}
interface Opened {
  readonly says: string
  readonly icon?: IconName
  readonly shown?: ReactNode
  readonly off?: boolean | undefined
  readonly children: ReactNode
  readonly look?: 'quiet' | 'plain' | 'main'
}

export function Over({ says, icon, shown, off, children, look }: Opened): ReactNode {
  const id = useId()
  return (
    <>
      <button
        type="button"
        className="ao-press"
        data-look={look ?? 'quiet'}
        title={says}
        aria-label={says}
        aria-haspopup="true"
        popoverTarget={id}
        disabled={off}
      >
        {icon === undefined ? null : <Icon name={icon} />}
        {shown}
        <Icon name="down" />
      </button>
      <div id={id} popover="auto" className="ao-over">
        {children}
      </div>
    </>
  )
}
const closeAround = (event: MouseEvent<HTMLElement>): void => {
  event.currentTarget.closest<HTMLElement>('[popover]')?.hidePopover()
}
export function MenuItems({ items }: { readonly items: readonly MenuItem[] }): ReactNode {
  return items.map((item) => (
    <div key={item.says} role="none" data-until={item.until}>
      {item.lineAbove === true ? <div className="ao-line" role="separator" /> : null}
      <button
        type="button"
        role={item.on === undefined ? 'menuitem' : 'menuitemcheckbox'}
        aria-checked={item.on}
        aria-label={item.tag === undefined ? undefined : item.says}
        aria-description={item.tag}
        className="ao-item"
        data-danger={item.danger === true ? 'yes' : undefined}
        disabled={item.off}
        onClick={(event) => {
          closeAround(event)
          item.onPress()
        }}
      >
        {item.on === true ? <Icon name="check" /> : item.icon === undefined ? null : <Icon name={item.icon} />}
        {item.says}
        {item.tag === undefined ? null : <Said>{item.tag}</Said>}
        {item.keys === undefined ? null : <kbd>{item.keys}</kbd>}
      </button>
    </div>
  ))
}
export function Menu({
  says,
  icon,
  shown,
  off,
  items,
  look,
}: Omit<Opened, 'children'> & { readonly items: readonly MenuItem[] }): ReactNode {
  const id = useId()
  return (
    <>
      <button
        type="button"
        className="ao-press"
        data-look={look ?? 'quiet'}
        title={says}
        aria-label={says}
        aria-haspopup="menu"
        popoverTarget={id}
        disabled={off}
      >
        {icon === undefined ? null : <Icon name={icon} />}
        {shown}
        {shown === undefined ? null : <Icon name="down" />}
      </button>
      <div id={id} popover="auto" role="menu" aria-label={says} className="ao-over ao-menu">
        <MenuItems items={items} />
      </div>
    </>
  )
}
