import type { Lifetime } from '@office/draw/editor'
import type { HostContext } from './host-forms.ts'

const named = /^--(color|font|border-radius|border-width|shadow)-[a-z0-9-]+$/, reaches = /url\(|image-set\(|[;{}]/i
const sides = ['top', 'right', 'bottom', 'left'] as const
export function dress(page: Document, { theme, styles, containerDimensions: room, safeAreaInsets: insets, displayMode }: HostContext): void {
  const { documentElement: root } = page, { style } = root, fonts = page.querySelector('#host-fonts')
  if (theme !== undefined) { root.dataset['theme'] = theme; style.colorScheme = theme }
  for (const [name, value] of Object.entries(styles?.variables ?? {})) if (named.test(name) && typeof value === 'string' && !reaches.test(value)) style.setProperty(name, value)
  if (fonts !== null && styles?.css?.fonts !== undefined) fonts.textContent = styles.css.fonts
  for (const side of sides) style.setProperty(`--safe-${side}`, `${insets?.[side] ?? 0}px`)
  const isFixed = room?.height !== undefined || displayMode === 'fullscreen'
  root.dataset['height'] = isFixed ? 'fixed' : 'own'
  style.setProperty('--most-height', room?.maxHeight === undefined ? 'none' : `${room.maxHeight}px`)
}
export function tellSize(page: Window, life: Lifetime, tell: (size: { readonly width: number; readonly height: number }) => void): (element: HTMLElement) => () => void {
  return (element) => {
    let last = ''
    const watcher = new page.ResizeObserver(() => {
      const { width, height } = element.getBoundingClientRect(), size = { width: Math.ceil(width), height: Math.ceil(height) }, key = `${size.width} ${size.height}`
      if (key !== last && size.height > 0) { last = key; tell(size) }
    })
    watcher.observe(element)
    return life.until(() => { watcher.disconnect() })
  }
}
