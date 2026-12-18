import { isRefusal, refuse } from '@office/core'
import { child, element, withChildren, type Element } from '@office/ooxml'
import type { BlockInput, CellInput, CellLook, ParagraphInput, PictureInput, RunInput, TableInput, Words } from './content-input.ts'
import type { BlockId } from './ids.ts'
import type { Making } from './making.ts'
import type { Room } from './measures.ts'
import { inlinePicture } from './picture-drawing.ts'
import { fieldRuns } from './field-results.ts'
import { uploadedPicture } from './picture-size.ts'
import { lineElement, shading, withParagraphStyle, withTextStyle, type ParagraphStyleInput, type TextStyleInput } from './style-input.ts'
import type { Invalid } from './targets.ts'
import { cleanText, runOf } from './text-changes.ts'
import { put, setting, setOrDrop, twips, withId } from './tree.ts'

export const filled = (e: Element): Element | undefined => (e.children.length === 0 ? undefined : e)
export function runsFor(making: Making, words: Words, look: Element | undefined, block: BlockId): readonly Element[] | Invalid {
  const out: Element[] = [], under = look ?? element('w:rPr')
  for (const run of typeof words === 'string' ? [{ text: words } satisfies RunInput] : words) {
    const styled = run.style === undefined ? under : withTextStyle(under, run.style, making.theme)
    if ('linked' in run) { const made = making.linked(run.linked, filled(styled), block); if (isRefusal(made)) return made; out.push(made); continue }
    if ('field' in run) { out.push(...fieldRuns(run.field === 'page' ? 'PAGE' : run.field === 'pages' ? 'NUMPAGES' : 'SECTIONPAGES', '1', filled(styled))); continue }
    const name = run.named === undefined ? (run.link === undefined ? undefined : making.standard('Hyperlink')) : making.named(run.named, 'character')
    if (isRefusal(name)) return name
    const made = [runOf(cleanText(run.text), filled(name === undefined ? styled : put(styled, setting('w:rStyle', name))))], linked = run.link === undefined ? made : making.hyperlink(run.link, made)
    if (isRefusal(linked)) return linked
    out.push(...('name' in linked ? [linked] : linked))
  }
  return out.filter((e) => e.name !== 'w:r' || e.children.some((c) => typeof c !== 'string' && c.name !== 'w:rPr'))
}
export function inLines(words: Words): readonly Words[] {
  if (typeof words === 'string') return cleanText(words).split('\n')
  const lines: RunInput[][] = [[]]
  for (const run of words) {
    if (!('text' in run)) { lines.at(-1)?.push(run); continue }
    cleanText(run.text).split('\n').forEach((text, i) => { if (i > 0) lines.push([]); if (text !== '') lines.at(-1)?.push({ ...run, text }) })
  }
  return lines.map((l) => (l.length === 0 ? '' : l))
}
export function listed(making: Making, settings: Element, style: ParagraphStyleInput): Element | Invalid {
  const { bullet, level } = style, now = child(settings, 'w:numPr')
  if (bullet === undefined && level === undefined) return settings
  if (bullet === null) return withChildren(settings, settings.children.filter((c) => c !== now))
  if (bullet === 'none') return put(settings, element('w:numPr', {}, [setting('w:ilvl', 0), setting('w:numId', 0)]))
  const list = bullet === undefined ? child(now, 'w:numId')?.attributes['w:val'] : making.list(bullet)
  if (list === undefined || list === '0') return refuse('invalid', 'A level belongs to a list. Say which bullet or numbering as well')
  return put(settings, element('w:numPr', {}, [setting('w:ilvl', (level ?? 1) - 1), setting('w:numId', list)]))
}
export function paragraphSettings(making: Making, before: Element, named: string | undefined, style: ParagraphStyleInput | undefined): Element | Invalid {
  const id = named === undefined ? undefined : making.named(named, 'paragraph')
  if (isRefusal(id)) return id
  const bulleted = style?.bullet !== undefined && style.bullet !== null && style.bullet !== 'none', plain = child(before, 'w:pStyle') === undefined && id === undefined
  let next = id === undefined ? before : put(before, setting('w:pStyle', id))
  if (bulleted && plain) next = put(next, setting('w:pStyle', making.standard('ListParagraph')))
  if (style === undefined) return next
  const inList = listed(making, next, style)
  return isRefusal(inList) ? inList : withParagraphStyle(inList, style, making.theme)
}
export function paragraphsFor(making: Making, input: ParagraphInput, settings: Element = element('w:pPr')): readonly Element[] | Invalid {
  const own = paragraphSettings(making, settings, input.named, input.style), look = input.text === undefined ? undefined : filled(withTextStyle(element('w:rPr'), input.text, making.theme)), out: Element[] = []
  if (isRefusal(own)) return own
  for (const line of inLines(input.paragraph)) {
    const id = making.block(), runs = runsFor(making, line, look, id)
    if (isRefusal(runs)) return runs
    out.push(withId(element('w:p', {}, [filled(look === undefined ? own : put(own, look)), ...runs]), id))
  }
  return out
}
export function pictureFor(making: Making, input: PictureInput, room: Room): Element | Invalid {
  const file = uploadedPicture(making.context, input.upload)
  if (isRefusal(file)) return file
  const { width: w, height: h } = file, across = input.width ?? (input.height === undefined ? w : (w * input.height) / h), down = input.height ?? (input.width === undefined ? h : (h * input.width) / w)
  const fits = input.width === undefined && input.height === undefined ? Math.min(1, room.width / (file.turned % 180 === 90 ? h : w), (room.height * 0.9) / (file.turned % 180 === 90 ? w : h)) : 1, number = making.number()
  return element('w:r', {}, [inlinePicture({ relation: making.picture(file), number, name: 'Picture', description: input.description, width: across * fits, height: down * fits, turned: file.turned })])
}
export function cellSettings(making: Making, before: Element, look: CellLook): Element {
  let next = look.fill === undefined ? before : look.fill === null ? withChildren(before, before.children.filter((c) => typeof c === 'string' || c.name !== 'w:shd')) : put(before, shading(making.theme, look.fill))
  if (look.vertical !== undefined) next = put(next, setting('w:vAlign', look.vertical === 'middle' ? 'center' : look.vertical))
  if (look.borders !== undefined) {
    let borders = child(next, 'w:tcBorders') ?? element('w:tcBorders')
    for (const side of ['top', 'bottom', 'left', 'right'] as const) { const line = look.borders[side]; if (line !== undefined) borders = put(borders, lineElement(`w:${side}`, line, making.theme)) }
    next = put(next, borders)
  }
  return next
}
export interface CellPlan { readonly width: number; readonly right: boolean }
export function cellFor(making: Making, input: CellInput, plan: CellPlan): Element | Invalid {
  const look: Exclude<CellInput, string> = typeof input === 'string' ? { text: input } : input
  const align: ParagraphStyleInput = plan.right && look.paragraph?.align === undefined ? { align: 'right' } : {}, text: TextStyleInput = look.style ?? {}
  const inside = paragraphsFor(making, { paragraph: look.text ?? '', ...(look.named === undefined ? {} : { named: look.named }), style: { ...align, ...look.paragraph }, text })
  return isRefusal(inside) ? inside : withId(element('w:tc', {}, [cellSettings(making, element('w:tcPr', {}, [element('w:tcW', { 'w:w': twips(plan.width), 'w:type': 'dxa' })]), look), ...inside]), making.block())
}
const textIn = (cell: CellInput | undefined): string => { const words = typeof cell === 'object' ? cell.text ?? '' : cell ?? ''; return typeof words === 'string' ? words : words.map((r) => ('text' in r ? r.text : '00000000')).join('') }
const looksNumeric = (text: string): boolean => /^[\s(\u2212+-]*[$€£¥]?\s*\(?[\d.,\s]*\d[\d.,\s]*\)?\s*(%|x|bn|m|k|bps|pp)?\)?\s*$/i.test(text)
export function columnPlans(input: Pick<TableInput, 'rows' | 'widths' | 'headerRows'>, room: number): readonly CellPlan[] {
  const count = input.rows.reduce((most, r) => Math.max(most, r.length), 1), body = input.rows.slice(input.headerRows)
  const longest = Array.from({ length: count }, (_, c) => input.rows.reduce((most, r) => Math.max(most, ...textIn(r[c]).split('\n').map((l) => l.length)), 0)), weights = longest.map((n) => Math.max(7, Math.min(42, n + 2))), sum = weights.reduce((a, b) => a + b, 0)
  return weights.map((weight, c) => {
    const texts = body.map((r) => textIn(r[c]).trim()).filter((t) => t !== '' && t !== '-' && t !== '–' && !/^n\.?\/?[am]\.?$/i.test(t))
    return { width: input.widths?.[c] ?? (room * weight) / sum, right: texts.length > 0 && texts.every(looksNumeric) }
  })
}
export function rowFor(making: Making, cells: readonly CellInput[], plans: readonly CellPlan[], header: boolean): Element | Invalid {
  const made: Element[] = []
  for (const [c, plan] of plans.entries()) { const cell = cellFor(making, cells[c] ?? '', plan); if (isRefusal(cell)) return cell; made.push(cell) }
  const settings = setOrDrop(setOrDrop(element('w:trPr'), 'w:cantSplit', true), 'w:tblHeader', header ? true : undefined)
  return withId(element('w:tr', {}, [settings, ...made]), making.block())
}
export function tableFor(making: Making, input: TableInput, room: number): Element | Invalid {
  const plans = columnPlans(input, room), width = plans.reduce((sum, p) => sum + p.width, 0), { sheet } = making.doc.formatting
  const style = input.named !== undefined ? making.named(input.named, 'table') : sheet.named('Finance Table', 'table')?.id ?? sheet.named('Table Grid', 'table')?.id
  if (isRefusal(style)) return style
  if (width > room + 1 && input.widths !== undefined) return refuse('invalid', `The columns are ${Math.round(width)} points wide together, and there is room for ${Math.round(room)}`)
  const rows: Element[] = []
  for (const [r, cells] of input.rows.entries()) { const row = rowFor(making, cells, plans, r < input.headerRows); if (isRefusal(row)) return row; rows.push(row) }
  const line = (name: string): Element => lineElement(name, {}, making.theme), bare = style === undefined ? element('w:tblBorders', {}, ['w:top', 'w:left', 'w:bottom', 'w:right', 'w:insideH', 'w:insideV'].map(line)) : undefined
  const look = { 'w:val': input.headerRows > 0 ? (input.totalRow ? '0460' : '0420') : input.totalRow ? '0440' : '0400', 'w:firstRow': input.headerRows > 0, 'w:lastRow': input.totalRow, 'w:firstColumn': false, 'w:lastColumn': false, 'w:noHBand': false, 'w:noVBand': true }
  return withId(element('w:tbl', {}, [
    element('w:tblPr', {}, [style === undefined ? undefined : setting('w:tblStyle', style), element('w:tblW', { 'w:w': twips(width), 'w:type': 'dxa' }), input.align === undefined || input.align === 'left' ? undefined : setting('w:jc', input.align === 'centre' ? 'center' : 'right'), bare, element('w:tblLayout', { 'w:type': 'fixed' }), element('w:tblLook', look)]),
    element('w:tblGrid', {}, plans.map((p) => withId(element('w:gridCol', { 'w:w': twips(p.width) }), making.block()))), ...rows,
  ]), making.block())
}
export function blocksFor(making: Making, inputs: readonly BlockInput[], room: Room): readonly Element[] | Invalid {
  const out: Element[] = []
  for (const input of inputs) {
    if (!('paragraph' in input) || input.style?.bullet === undefined || input.style.bullet === null || input.style.bullet === 'none') making.endLists()
    const made = 'paragraph' in input ? paragraphsFor(making, input) : 'table' in input ? tableFor(making, input.table, room.width) : pictureFor(making, input.picture, room)
    if (isRefusal(made)) return made
    if (!('name' in made)) { out.push(...made); continue }
    if (made.name === 'w:tbl') { out.push(made); continue }
    const align = 'picture' in input ? input.picture.align : undefined
    out.push(withId(element('w:p', {}, [filled(withParagraphStyle(element('w:pPr'), align === undefined ? {} : { align }, making.theme)), made]), making.block()))
  }
  return out
}
