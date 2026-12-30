import { loadFonts } from '@office/draw'
import { createRoot } from 'react-dom/client'
import { flushSync } from 'react-dom'
import { report } from './report.ts'

const fonts = await loadFonts(async (file) => new Uint8Array(await (await fetch('/fonts/' + file)).arrayBuffer()))
function mount(element: HTMLDivElement) {
  const result = report(fonts)
  const image = new Image()
  image.src = 'data:image/svg+xml,' + encodeURIComponent(result.svg)
  image.alt = 'Recalculated total ' + result.after
  element.dataset['result'] = JSON.stringify(result)
  element.replaceChildren(image)
  return () => {
    image.remove()
  }
}

const plain = document.querySelector<HTMLDivElement>('#plain'),
  react = document.getElementById('react')
if (plain === null || react === null) throw new Error('Missing sample container')
mount(plain)
const root = createRoot(react)
for (let i = 0; i < 12; i++) {
  flushSync(() => root.render(<div key={i} ref={mount} />))
}
