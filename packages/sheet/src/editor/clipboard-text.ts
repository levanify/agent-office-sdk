import { copiedCellsMark, type CopiedCells } from '@office/draw/editor'
import type { Doubt } from '../model/cell.ts'

export function textOfRows(rows: readonly (readonly string[])[]): string {
  return rows.map((row) => row.map((text) => (/["\t\n\r]/.test(text) ? `"${text.replaceAll('"', '""')}"` : text)).join('\t')).join('\r\n')
}
export function rowsOfText(text: string): readonly (readonly string[])[] {
  const rows: string[][] = [[]], body = text.replace(/\r\n?/g, '\n').replace(/\n$/, '')
  let at = 0
  while (at <= body.length) {
    const quoted = body[at] === '"' ? /^"((?:[^"]|"")*)"(?=\t|\n|$)/.exec(body.slice(at)) : null
    const stop = quoted === null ? /[\t\n]/.exec(body.slice(at))?.index ?? body.length - at : quoted[0].length
    rows.at(-1)?.push(quoted === null ? body.slice(at, at + stop) : (quoted[1] ?? '').replaceAll('""', '"'))
    const after = body[at + stop]
    if (after === undefined) break
    if (after === '\n') rows.push([])
    at += stop + 1
  }
  return rows
}
const escaped = (text: string): string => text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;')
export interface ClipCell { readonly text: string; readonly css: string; readonly value: number | string | boolean | undefined; readonly format: string; readonly state?: Doubt | undefined; readonly rows: number; readonly columns: number }
export function tableOfCells(id: string, rows: readonly (readonly (ClipCell | undefined)[])[], from?: CopiedCells): string {
  const lines = rows.map((row) => `<tr>${row.map((cell) => {
    if (cell === undefined) return ''
    const { text, css, value, format, state, rows: tall, columns: wide } = cell, number = typeof value === 'number' && state === undefined ? ` x:num="${value}"` : '', kept = value === undefined ? '' : ` data-ao-value="${escaped(JSON.stringify(value))}"`, doubt = state === undefined ? '' : ` data-ao-state="${state}"`, shown = format === 'General' ? '' : ` data-ao-format="${escaped(format)}"`, code = format === 'General' ? '' : `mso-number-format:${escaped(`"${format.replaceAll('\\', '\\\\').replaceAll('"', '\\0022')}"`)};`
    return `<td${tall > 1 ? ` rowspan="${tall}"` : ''}${wide > 1 ? ` colspan="${wide}"` : ''}${number}${kept}${doubt}${shown} style="${escaped(css)}${code}">${escaped(text).replaceAll('\n', '<br>')}</td>`
  }).join('')}</tr>`).join('')
  return `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><body><table data-ao-clip="${id}"${from === undefined ? '' : ` ${copiedCellsMark}="${escaped(JSON.stringify(from))}"`} style="border-collapse:collapse">${lines}</table></body></html>`
}
export const clipIn = (html: string): string | undefined => /data-ao-clip="([\w-]+)"/.exec(html)?.[1]
