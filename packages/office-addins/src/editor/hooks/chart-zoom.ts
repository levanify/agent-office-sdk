import type { Lifetime } from '@office/draw/editor'

export function chartZoom(lifetime: Lifetime, output: HTMLElement) {
  const controls = document.createElement('fieldset'), value = document.createElement('span')
  controls.className = 'chart-zoom'
  controls.setAttribute('aria-label', 'Chart zoom')
  controls.hidden = true
  value.setAttribute('aria-live', 'polite')
  output.before(controls)
  let percent = 100
  const button = (text: string, name: string, action: () => void) => {
    const element = document.createElement('button')
    element.textContent = text
    element.setAttribute('aria-label', name)
    element.title = name
    lifetime.listen<HTMLElementEventMap, 'click'>(element, 'click', action)
    return element
  }
  const less = button('−', 'Zoom out', () => set(percent - 50))
  const more = button('+', 'Zoom in', () => set(percent + 50))
  const fit = button('Fit', 'Fit chart', () => set(100))
  controls.append(less, value, more, fit)
  function set(next: number) {
    percent = Math.min(400, Math.max(100, next))
    value.textContent = String(percent) + '%'
    output.style.setProperty('--chart-scale', value.textContent)
    less.disabled = fit.disabled = percent === 100
    more.disabled = percent === 400
    if (percent === 100) output.querySelector('.chart-canvas')?.scrollTo(0, 0)
  }
  set(100)
  return {
    fit: () => set(100),
    show(content: HTMLElement | string) {
      controls.hidden = typeof content === 'string'
      const previous = output.querySelector('.chart-canvas')
      const x = previous?.scrollLeft ?? 0, y = previous?.scrollTop ?? 0
      output.replaceChildren(content)
      if (x !== 0 || y !== 0) output.querySelector('.chart-canvas')?.scrollTo(x, y)
    },
  }
}
