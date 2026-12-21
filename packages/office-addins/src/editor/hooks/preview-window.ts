import type { Lifetime } from '@office/draw/editor'
import type { PreviewWindow } from '../../model/preview-window.ts'
import type { Selection } from '../../model/selection.ts'

export function previewControls(life: Lifetime, kind: HTMLSelectElement, redraw: () => void) {
  const box = document.createElement('fieldset'), title = document.createElement('legend'), scope = document.createElement('p')
  title.textContent = 'Preview range'
  scope.textContent = 'Count from 1 within the selection. Worksheet insertion and sharing still use the original selection.'
  box.append(title, scope)
  kind.parentElement?.before(box)
  box.hidden = true
  const field = (name: string, minimum: number) => {
    const label = document.createElement('label'), input = document.createElement('input')
    input.type = 'number'
    input.min = String(minimum)
    label.append(name, input)
    box.append(label)
    return input
  }
  const top = field('First row', 1), left = field('First column', 1)
  const height = field('Row count', 2), width = field('Column count', 2)
  const orientation = document.createElement('label'), transpose = document.createElement('input'), reset = document.createElement('button')
  transpose.type = 'checkbox'
  orientation.append(transpose, 'Transpose preview')
  reset.textContent = 'Reset preview range'
  box.append(orientation, reset)
  let dimensions: PreviewWindow | undefined
  function full() {
    top.value = '1'
    left.value = '1'
    width.value = width.max
    height.value = height.max
    transpose.checked = false
    dimensions = undefined
  }
  life.listen<HTMLElementEventMap, 'input'>(box, 'input', () => {
    dimensions = {
      top: top.valueAsNumber - 1, left: left.valueAsNumber - 1,
      width: width.valueAsNumber, height: height.valueAsNumber, transpose: transpose.checked,
    }
    redraw()
  })
  life.listen<HTMLElementEventMap, 'click'>(reset, 'click', () => { full(); redraw() })
  return {
    read: () => dimensions,
    load(source: Selection | undefined) {
      box.hidden = !source
      width.max = left.max = source ? String(source.fields.length) : ''
      height.max = top.max = source ? String(source.rows.length) : ''
      full()
    },
  }
}
