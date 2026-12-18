export function watchDrawing() {
  const grid = '.ao-grid-picture', pen = CanvasRenderingContext2D.prototype, copy = new OffscreenCanvas(1, 1), on = copy.getContext('2d', { willReadFrequently: true }), letters = new Map(), waiting = new Set()
  const seen = globalThis.drawing = { drawn: 0, letters, keeps: false, after: undefined, planned: () => waiting.size }
  const isGrid = (context) => context.canvas instanceof HTMLCanvasElement && context.canvas.matches(grid)
  const sign = Object.assign(document.createElement('div'), { id: 'drawn' })
  sign.style.cssText = 'position:fixed;left:0;top:0;width:8px;height:8px;z-index:99999;background:rgb(0,0,77)'
  const keep = () => {
    const { data, width } = on.getImageData(0, 0, copy.width, copy.height), at = [], colours = [], box = document.querySelector(grid).getBoundingClientRect(), over = [...document.querySelectorAll('.ao-cell-text, .ao-sheet-field, .ao-sheet-help')].map((e) => e.getBoundingClientRect())
    for (let i = 3; i < data.length; i += 4) if (data[i] === 255) {
      const n = (i - 3) / 4, x = n % width + box.x, y = Math.floor(n / width) + box.y
      if (over.some((o) => x >= o.left - 2 && x <= o.right + 2 && y >= o.top - 2 && y <= o.bottom + 2)) continue
      at.push([x, y]); colours.push([data[i - 3], data[i - 2], data[i - 1]])
    }
    letters.set(seen.drawn, { at, colours })
  }
  for (const name of ['save', 'restore', 'beginPath', 'rect', 'clip', 'translate', 'rotate', 'scale', 'transform', 'setTransform', 'resetTransform']) {
    const own = pen[name]
    pen[name] = function (...given) {
      if (isGrid(this)) {
        if (name === 'setTransform') {
          copy.width = this.canvas.width; copy.height = this.canvas.height; seen.drawn++
          if (!sign.isConnected) document.body.append(sign)
          sign.style.background = `rgb(${seen.drawn & 255},${seen.drawn >> 8},77)`
          queueMicrotask(() => { if (seen.keeps) keep(); seen.after?.(this) })
        }
        on[name](...given)
      }
      return own.apply(this, given)
    }
  }
  const fill = pen.fill
  pen.fill = function (...given) {
    if (isGrid(this) && given.length === 1 && given[0] instanceof Path2D) { on.globalAlpha = this.globalAlpha; on.fillStyle = this.fillStyle; on.fill(given[0]) }
    return fill.apply(this, given)
  }
  const ask = globalThis.requestAnimationFrame, stop = globalThis.cancelAnimationFrame
  globalThis.requestAnimationFrame = (go) => { const id = ask((time) => { waiting.delete(id); go(time) }); waiting.add(id); return id }
  globalThis.cancelAnimationFrame = (id) => { waiting.delete(id); stop(id) }
}

export async function hiddenLetters(page, pictures) {
  const found = { pictures: 0, letters: 0, hidden: [] }
  for (const picture of pictures) {
    const one = await page.evaluate(async (data) => {
      const image = await createImageBitmap(await (await fetch(`data:image/png;base64,${data}`)).blob()), on = new OffscreenCanvas(image.width, image.height).getContext('2d', { willReadFrequently: true })
      on.drawImage(image, 0, 0)
      const { data: seen, width } = on.getImageData(0, 0, image.width, image.height), sharp = width / innerWidth, pixel = (x, y) => { const i = (Math.round(y * sharp) * width + Math.round(x * sharp)) * 4; return [seen[i], seen[i + 1], seen[i + 2]] }, [low, high, sign] = pixel(3, 3), drawn = globalThis.drawing.letters.get(low + high * 256)
      if (sign !== 77 || drawn === undefined) return undefined
      let hidden = 0, where
      drawn.at.forEach(([x, y], i) => { const is = pixel(x, y); if (is.some((c, k) => Math.abs(c - drawn.colours[i][k]) > 130)) { hidden++; where ??= [Math.round(x), Math.round(y)] } })
      return { number: low + high * 256, letters: drawn.at.length, hidden, where }
    }, picture)
    if (one === undefined) continue
    found.pictures++; found.letters += one.letters
    if (one.hidden > 0) found.hidden.push(one)
  }
  return found
}

const piecesOf = (element) => {
  const pieces = [], walk = document.createTreeWalker(element, NodeFilter.SHOW_TEXT), range = document.createRange()
  for (let node = walk.nextNode(); node !== null; node = walk.nextNode()) {
    const style = getComputedStyle(node.parentElement), paper = (() => { for (let up = node.parentElement; up !== null; up = up.parentElement) { const { backgroundColor } = getComputedStyle(up); if (!/, 0\)$|^transparent$/.test(backgroundColor)) return backgroundColor } return 'rgb(255, 255, 255)' })()
    let line
    for (let i = 0; i < node.length; i++) {
      range.setStart(node, i); range.setEnd(node, i + 1)
      const { x, y, width, height } = range.getBoundingClientRect(), letter = node.data[i]
      if (width < 0.5 || letter.trim() === '' && line === undefined) continue
      if (line === undefined || Math.abs(line.y - y) > 2) { line = { text: '', letters: [], x, y, height, paper, colour: style.color, font: style.font, spacing: style.letterSpacing, features: style.fontFeatureSettings, numeric: style.fontVariantNumeric }; pieces.push(line) }
      line.text += letter; line.letters.push({ letter, x, y, width, height })
    }
  }
  return pieces
}
const write = ([all, smoothing]) => {
  document.body.replaceChildren()
  const range = document.createRange()
  for (const p of all) {
    const back = document.createElement('div'), last = p.letters.at(-1)
    back.style.cssText = `position:fixed;left:${p.x - 4}px;top:${p.y - 4}px;width:${last.x + last.width - p.x + 8}px;height:${p.height + 8}px;background:${p.paper}`
    document.body.append(back)
  }
  for (const p of all) {
    const text = document.createElement('span')
    text.textContent = p.text
    text.style.cssText = 'position:fixed;left:0;top:0;white-space:pre'
    Object.assign(text.style, { font: p.font, color: p.colour, letterSpacing: p.spacing, fontFeatureSettings: p.features, fontVariantNumeric: p.numeric, webkitFontSmoothing: smoothing })
    document.body.append(text)
    range.setStart(text.firstChild, 0); range.setEnd(text.firstChild, 1)
    const at = range.getBoundingClientRect()
    text.style.left = `${p.x - at.x}px`; text.style.top = `${p.y - at.y}px`
  }
}
const unlike = async ([shown, anew, all]) => {
  const read = async (data) => { const image = await createImageBitmap(await (await fetch(`data:image/png;base64,${data}`)).blob()), on = new OffscreenCanvas(image.width, image.height).getContext('2d'); on.drawImage(image, 0, 0); return on.getImageData(0, 0, image.width, image.height) }
  const is = await read(shown), musts = await Promise.all(anew.map(read)), sharp = is.width / innerWidth, shifts = musts.flatMap((must) => [-1, 0, 1].flatMap((right) => [-1, 0, 1].map((down) => ({ must, right, down })))), wrong = []
  const off = ({ x, y, width, height }, { must, right, down }) => {
    let count = 0
    for (let py = Math.floor(y * sharp); py < (y + height) * sharp; py++) for (let px = Math.ceil(x * sharp); px < (x + width) * sharp - 1; px++) { const i = (py * is.width + px) * 4, k = ((py + down) * is.width + px + right) * 4; if ([0, 1, 2].some((c) => Math.abs(is.data[i + c] - must.data[k + c]) > 90)) count++ }
    return count
  }
  for (const { letters, text } of all) {
    const counts = shifts.map((shift) => letters.map((letter) => off(letter, shift))), sums = counts.map((list) => list.reduce((a, b) => a + b, 0))
    counts[sums.indexOf(Math.min(...sums))].forEach((count, n) => { if (count > 2 * sharp) wrong.push(`"${letters[n].letter}" at place ${n + 1} of "${text}"`) })
  }
  return { letters: all.reduce((sum, p) => sum + p.letters.length, 0), wrong }
}
export async function changedLetters(page, clean, selector) {
  const pieces = await page.locator(selector).first().evaluate(piecesOf), shown = (await page.screenshot()).toString('base64'), anew = []
  await clean.setViewportSize(page.viewportSize())
  await clean.setContent('<!doctype html><meta charset="utf-8"><body style="margin:0;background:#fff"></body>')
  for (const smoothing of ['auto', 'antialiased']) { await clean.evaluate(write, [pieces, smoothing]); anew.push((await clean.screenshot()).toString('base64')) }
  return clean.evaluate(unlike, [shown, anew, pieces])
}
