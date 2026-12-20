import type { Lifetime } from '@office/draw/editor'
import type { Plot } from '../../model/advanced.ts'
import { MarkStyles } from '../../model/mark-style.ts'

export function markPanel(life: Lifetime, container: HTMLElement, redraw: () => void) {
  const panel = document.createElement('fieldset'), heading = document.createElement('legend')
  const label = document.createElement('input'), color = document.createElement('input'), warning = document.createElement('p')
  label.setAttribute('aria-label', 'Mark label')
  color.setAttribute('aria-label', 'Mark color')
  warning.setAttribute('role', 'status')
  panel.append(heading, label, color)
  panel.hidden = true
  container.after(panel)
  let styles = new MarkStyles(), plan: Plot | undefined, selected: string | undefined
  const active = () => container.querySelector<SVGRectElement>('rect[aria-pressed="true"]')
  const clear = () => {
    active()?.setAttribute('aria-pressed', 'false')
    selected = undefined
    warning.textContent = ''
    heading.textContent = ''
    label.value = ''
    color.value = ''
    panel.hidden = true
  }
  const inspect = () => {
    const mark = plan?.marks.find((item) => item.id === selected)
    if (!mark) return clear()
    panel.hidden = false
    const current = styles.appearance(mark)
    label.value = current.label
    color.value = current.color
    heading.textContent = mark.label + ' · Value ' + String(mark.value)
    warning.textContent = ''
  }
  const activate = (node: EventTarget | null) => {
    if (!(node instanceof SVGElement)) return
    const target = node.closest('rect'), id = target?.dataset['id']
    if (!target || id === undefined || id === '') return
    active()?.setAttribute('aria-pressed', 'false')
    target.setAttribute('aria-pressed', 'true')
    selected = id
    inspect()
    label.focus()
  }
  life.listen<HTMLElementEventMap, 'click'>(container, 'click', (event) => activate(event.target))
  life.listen<HTMLElementEventMap, 'keydown'>(container, 'keydown', (event) => {
    if (event.key !== 'Enter' && event.key !== ' ') return
    event.preventDefault()
    activate(event.target)
  })
  life.listen<HTMLElementEventMap, 'keydown'>(panel, 'keydown', (event) => {
    if (event.key !== 'Escape') return
    event.preventDefault()
    const target = active()
    clear()
    target?.focus()
  })
  const button = (text: string, action: () => void) => {
    const element = document.createElement('button')
    element.textContent = text
    panel.append(element)
    life.listen<HTMLElementEventMap, 'click'>(element, 'click', action)
    return element
  }
  const save = (reset: boolean) => {
    if (!plan || selected === undefined || selected === '') return
    const failure = styles.edit(plan, selected, reset ? undefined : { label: label.value, color: color.value })
    warning.textContent = failure?.message ?? ''
    if (!failure) redraw()
  }
  button('Apply style', () => save(false))
  button('Reset style', () => save(true))
  const undo = button('Undo style', () => { styles.undo(); redraw() })
  const redo = button('Redo style', () => { styles.redo(); redraw() })
  panel.append(warning)
  return {
    reset(keepStyles = false) {
      if (!keepStyles) styles = new MarkStyles()
      clear()
    },
    show(plot: Plot | undefined, refreshed = false) {
      if (refreshed) styles.retain(plot)
      plan = plot
      undo.disabled = !styles.canUndo
      redo.disabled = !styles.canRedo
      inspect()
      return { styles, selected }
    },
  }
}
