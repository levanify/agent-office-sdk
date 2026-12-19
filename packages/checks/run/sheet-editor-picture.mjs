import { readFile } from 'node:fs/promises'

const font = new URL('../../draw/fonts/Carlito-Regular.ttf', import.meta.url), size = 11 * 96 / 72
const near = (text) => [...text].flatMap((sign, i) => (/\d/.test(sign) ? [1, 9].map((more) => `${text.slice(0, i)}${(Number(sign) + more) % 10}${text.slice(i + 1)}`) : sign === '-' ? [text.slice(1)] : []))

// Reads the texts out of a picture of the grid, without any of our code: Chrome writes every text that the ledger knows, and some that differ by one sign, and the one that fits the ink best has to be the right one.
export async function cellReader(context) {
  const page = await context.newPage()
  await page.evaluate(async ([data, name]) => { const face = new FontFace(name, Uint8Array.from(atob(data), (c) => c.charCodeAt(0))); await face.load(); document.fonts.add(face) }, [(await readFile(font)).toString('base64'), 'Judge'])
  return async (png, cells) => {
    const known = [...new Set(cells.map(({ text }) => text).filter((text) => text !== ''))]
    return page.evaluate(async ({ data, cells, known, size, width }) => {
      const image = await createImageBitmap(await (await fetch(`data:image/png;base64,${data}`)).blob()), sharp = image.width / width, read = { willReadFrequently: true }, whole = new OffscreenCanvas(image.width, image.height).getContext('2d', read)
      whole.drawImage(image, 0, 0)
      const inkOf = (context, x, y, w, h) => {
        const { data: seen } = context.getImageData(x, y, w, h), ink = new Float32Array(w * h), box = { left: w, right: -1, top: h, bottom: -1 }
        for (let i = 0; i < ink.length; i++) { const dark = 255 - (seen[i * 4] + seen[i * 4 + 1] + seen[i * 4 + 2]) / 3; if (dark < 40) continue; ink[i] = dark; const at = i % w, down = Math.floor(i / w); box.left = Math.min(box.left, at); box.right = Math.max(box.right, at); box.top = Math.min(box.top, down); box.bottom = Math.max(box.bottom, down) }
        return { ink, w, h, ...box }
      }
      const pen = new OffscreenCanvas(Math.ceil(200 * sharp), Math.ceil(30 * sharp)).getContext('2d', read), written = new Map()
      const write = (text) => {
        const there = written.get(text)
        if (there !== undefined) return there
        pen.fillStyle = '#fff'; pen.fillRect(0, 0, pen.canvas.width, pen.canvas.height); pen.fillStyle = '#000'; pen.font = `${size * sharp}px Judge`; pen.fillText(text, 10 * sharp, 20 * sharp)
        const made = { ...inkOf(pen, 0, 0, pen.canvas.width, pen.canvas.height), wide: pen.measureText(text).width / sharp }
        written.set(text, made)
        return made
      }
      const apart = (a, b) => {
        let best = Number.POSITIVE_INFINITY
        for (const dx of [-1, 0, 1]) for (const dy of [-1, 0, 1]) {
          let off = 0, all = 0
          for (let y = -1; y <= Math.max(a.bottom - a.top, b.bottom - b.top) + 1; y++) for (let x = -1; x <= Math.max(a.right - a.left, b.right - b.left) + 1; x++) {
            const at = (one, px, py) => (px < 0 || py < 0 || px >= one.w || py >= one.h ? 0 : one.ink[py * one.w + px]), p = at(a, a.left + x, a.top + y), q = at(b, b.left + x + dx, b.top + y + dy)
            off += Math.abs(p - q); all += p + q
          }
          best = Math.min(best, all === 0 ? 1 : off / all)
        }
        return best
      }
      const wrong = [], counts = { read: 0, empty: 0 }
      for (const { where, text, x, y, w, h, near, isCovered } of cells) {
        const seen = inkOf(whole, Math.round((x + 2) * sharp), Math.round((y + 1) * sharp), Math.round((w - 4) * sharp), Math.round((h - 3) * sharp))
        if (text === '') { if (!isCovered && seen.right >= 0) wrong.push(`${where} is empty, and something is drawn in it`); else if (!isCovered) counts.empty++; continue }
        if (write(text).wide > w - 6) continue
        if (seen.right < 0) { wrong.push(`${where} should show ${text}, and nothing is drawn`); continue }
        const [first] = [...new Set([text, ...known, ...near])].map((one) => ({ one, off: apart(seen, write(one)) })).sort((a, b) => a.off - b.off)
        if (first.one !== text) wrong.push(`${where} should show ${text}, and the picture reads ${first.one}`)
        counts.read++
        const isNumber = /^-?[\d.]+$/.test(text), gap = isNumber ? seen.w - 1 - seen.right : seen.left
        if (!text.startsWith('#') && gap > 4 * sharp) wrong.push(`${where} shows ${text} on the wrong side`)
      }
      return { wrong, ...counts }
    }, { data: png.toString('base64'), cells: cells.map((cell) => ({ ...cell, near: near(cell.text) })), known, size, width: cells.width })
  }
}
export function cellsOf(ledger, at, width) {
  const cells = []
  for (let row = 1; row <= 22; row++) for (let column = 1; column <= 7; column++) {
    const text = ledger.shown(at(column, row)), before = column === 1 ? '' : ledger.shown(at(column - 1, row))
    cells.push({ where: at(column, row), text, x: 34 + (column - 1) * 64, y: 22 + (row - 1) * 20, w: 64, h: 20, isCovered: before.length > 7 })
  }
  return Object.assign(cells, { width })
}
