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
  const inspect = () => {
    const mark = plan?.marks.find((item) => item.id === selected)
    panel.hidden = !mark
    if (!mark) return
    const current = styles.appearance(mark)
    label.value = current.label
    color.value = current.color
    heading.textContent = 'Value ' + String(mark.value)
    warning.textContent = ''
  }
  const activate = (node: EventTarget | null) => {
    if (!(node instanceof SVGElement)) return
    const target = node.closest('rect'), id = target?.dataset['id']
    if (!target || id === undefined || id === '') return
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
      warning.textContent = ''
      heading.textContent = ''
      label.value = ''
      color.value = ''
      selected = undefined
      panel.hidden = true
    },
    show(plot: Plot | undefined, refreshed = false) {
      if (refreshed) styles.retain(plot)
      plan = plot
      undo.disabled = !styles.canUndo
      redo.disabled = !styles.canRedo
      inspect()
      return styles
    },
  }
}
