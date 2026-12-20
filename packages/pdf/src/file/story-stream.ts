import type { Story } from '../model/text-box.ts'
import { pieces } from '../model/text-style.ts'
import type { Sheet } from './page-tree.ts'

function channels(color: string): string {
  return [1, 3, 5].map((i) => Number((Number.parseInt(color.slice(i, i + 2), 16) / 255).toFixed(5))).join(' ')
}

export function operators(page: Sheet, story: Story): string {
  const x = page.left + story.box.x, y = (5 * (page.top - story.box.y) - 4 * story.size) / 5
  const rows = pieces(story).map((line) => line.map(({ text, bold, color }) => {
    const face = story.styles === undefined ? '' : '/AO' + (bold ? 'B' : '') + ' ' + story.size + ' Tf ' + channels(color) + ' rg '
    return face + '(' + text.replaceAll(/[()\\]/g, '\\$&') + ') Tj'
  }).join(' '))
  return 'BT /AO ' + story.size + ' Tf ' + x + ' ' + y + ' Td ' + rows.join(' 0 -' + (6 * story.size / 5) + ' Td ') + ' ET'
}

export function readStory(body: string, soft: ReadonlySet<number>) {
  let text = '', at = 0, line = 0
  const styles: { readonly start: number; readonly end: number; readonly font: string; readonly weight: string; readonly color: string }[] = []
  for (const item of body.matchAll(/\(((?:[^()\\]|\\[()\\])*)\) Tj/g)) {
    const lead = body.slice(at, item.index), value = item[1] ?? ''
    if (at > 0 && lead.includes(' Td ') && !soft.has(++line)) text += '\n'
    const start = text.length
    text += value.replaceAll(/\\([()\\])/g, '$1')
    const setting = /\/AO(B?) \d+ Tf ([\d.]+) ([\d.]+) ([\d.]+) rg $/.exec(lead)
    if (setting !== null) {
      const color = '#' + setting.slice(2).map((n) => Math.round(Number(n) * 255).toString(16).padStart(2, '0')).join('')
      const weight = setting[1] === 'B' ? 'bold' : 'normal'
      const previous = styles.at(-1)
      if (previous !== undefined && previous.end === start && previous.color === color && previous.weight === weight) styles[styles.length - 1] = { ...previous, end: text.length }
      else if (weight === 'bold' || color !== '#000000') styles.push({ start, end: text.length, font: 'Courier', weight, color })
    }
    at = item.index + item[0].length
  }
  return styles.length === 0 ? { text } : { text, styles }
}
