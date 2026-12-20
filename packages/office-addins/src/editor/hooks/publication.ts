import { isRefusal } from '@office/core'
import type { Lifetime } from '@office/draw/editor'
import type { Selection } from '../../model/selection.ts'
import { publicationData } from '../../model/publication.ts'

export function publication(life: Lifetime, parent: HTMLElement) {
  const section = document.createElement('fieldset'), title = document.createElement('legend'), fields = document.createElement('div')
  const preview = document.createElement('button'), publish = document.createElement('button'), payload = document.createElement('section')
  const explanation = document.createElement('p')
  title.textContent = 'Share with Decks'
  preview.textContent = 'Preview publication'
  publish.textContent = 'Publish'
  publish.disabled = true
  payload.setAttribute('aria-label', 'Publication data')
  payload.setAttribute('aria-live', 'polite')
  explanation.textContent = 'No authorized deck connected. Preview visible rows only. Formulas stay in Excel.'
  section.append(title, explanation, fields, preview, payload, publish)
  section.hidden = true
  parent.append(section)
  let current: Selection | undefined
  life.listen<HTMLElementEventMap, 'change'>(fields, 'change', () => payload.replaceChildren())
  life.listen<HTMLElementEventMap, 'click'>(preview, 'click', () => {
    if (!current) return
    const indices = Array.from(fields.querySelectorAll('input:checked'), (box) => Number(box.getAttribute('value')))
    const data = publicationData(current, indices)
    if (isRefusal(data)) {
      payload.textContent = data.message
      return
    }
    const text = document.createElement('pre')
    text.textContent = JSON.stringify(data, undefined, 2)
    payload.replaceChildren(text)
  })
  return (snapshot?: Selection) => {
    current = snapshot
    fields.replaceChildren()
    payload.replaceChildren()
    section.hidden = !snapshot
    if (!snapshot || snapshot.hiddenRows[0]) return
    for (const [i, cell] of (snapshot.rows[0] ?? []).entries()) {
      if (snapshot.hiddenColumns[i] || cell.kind !== 'text' || cell.value.trim() === '') continue
      const label = document.createElement('label'), box = document.createElement('input')
      box.type = 'checkbox'
      box.value = String(i)
      label.append(box, cell.value)
      fields.append(label)
    }
  }
}
