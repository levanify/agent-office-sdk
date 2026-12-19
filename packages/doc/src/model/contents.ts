import { isRefusal, refuse } from '@office/core'
import { child, element, type Element } from '@office/ooxml'
import { bookmarkOn, wholeOfParagraph } from './bookmarks.ts'
import { contentsThere } from './contents-lines.ts'
import type { DocReader } from './doc.ts'
import { drawnWords } from './drawn-words.ts'
import { fieldRuns } from './field-results.ts'
import { fieldsIn, readContentsCode, type ContentsChoice, type LongField } from './fields.ts'
import type { BlockId } from './ids.ts'
import type { Making } from './making.ts'
import { roomAt } from './measures.ts'
import { found, type Invalid } from './targets.ts'
import { runOf } from './text-changes.ts'
import { setting, twips, valueOf, withId } from './tree.ts'

export interface Entry { readonly block: BlockId; readonly level: number; readonly label: string; readonly text: string }
export const listsStyleOf = (doc: DocReader, code: string, p: Element): boolean => { const name = (doc.formatting.sheet.style(valueOf(child(p, 'w:pPr'), 'w:pStyle'))?.name ?? '').toLowerCase(); return readContentsCode(code).styles.some(([listed]) => listed.toLowerCase() === name) }
export function entriesFor(doc: DocReader, choice: ContentsChoice): readonly Entry[] {
  const { sheet } = doc.formatting, named = new Map(choice.styles.map(([name, level]) => [name.toLowerCase(), level])), lines = new Set(contentsThere(doc).flatMap((c) => c.paragraphs))
  return doc.blocks.flatMap((b) => {
    if (b.kind !== 'paragraph' || lines.has(b.element)) return []
    const own = child(b.element, 'w:pPr'), style = sheet.style(valueOf(own, 'w:pStyle')), listed = named.get((style?.name ?? '').toLowerCase()), outline = doc.formatting.paragraph(b.element).outline, direct = valueOf(own, 'w:outlineLvl') !== undefined
    const level = listed ?? (outline === undefined || (direct && !choice.outline) || outline + 1 < choice.from || outline + 1 > choice.to ? undefined : outline + 1), text = level === undefined ? '' : drawnWords(doc, b.element).replaceAll(/\s+/g, ' ').trim()
    return level === undefined || text === '' ? [] : [{ block: b.id, level, label: doc.label(b.id)?.text ?? '', text }]
  })
}
export interface ContentsPlan { readonly code: string; readonly choice: ContentsChoice; readonly near: BlockId | null; readonly first: BlockId }
export const contentsCode = (from: number, to: number): string => `TOC \\o "${from}-${to}" \\h \\z \\u`
const mark = (kind: string, dirty = false): Element => element('w:r', {}, [element('w:fldChar', { 'w:fldCharType': kind, 'w:dirty': dirty ? 'true' : undefined })])
export function contentsParagraphs(making: Making, { code, choice, near, first }: ContentsPlan): readonly Element[] {
  const { doc } = making, entries = entriesFor(doc, choice), width = roomAt(doc, near).width
  const opening = [mark('begin', true), element('w:r', {}, [element('w:instrText', { 'xml:space': 'preserve' }, [` ${code} `])]), mark('separate')], style = (level: number): string => making.standard(`TOC${Math.min(6, level)}`)
  if (entries.length === 0) return [withId(element('w:p', {}, [element('w:pPr', {}, [setting('w:pStyle', style(1))]), ...opening, runOf('There are no headings yet', undefined), mark('end')]), first)]
  return entries.map((entry, i) => {
    const p = doc.find(entry.block), name = p === undefined ? '' : bookmarkOn(making, entry.block, wholeOfParagraph(p), '_Toc'), start = 14 * (entry.level - 1)
    const tabs = element('w:tabs', {}, [...(entry.label === '' ? [] : [element('w:tab', { 'w:val': 'left', 'w:pos': twips(start + 14 + 8 * entry.level) })]), element('w:tab', { 'w:val': 'right', 'w:leader': 'dot', 'w:pos': twips(width) })])
    const link = element('w:hyperlink', { 'w:anchor': name, 'w:history': '1' }, [runOf(`${entry.label === '' ? '' : `${entry.label}\t`}${entry.text}\t`, undefined), ...fieldRuns(`PAGEREF ${name} \\h`, '?', undefined, true)])
    return withId(element('w:p', {}, [element('w:pPr', {}, [setting('w:pStyle', style(entry.level)), tabs]), ...(i === 0 ? opening : []), link, ...(i === entries.length - 1 ? [mark('end')] : [])]), i === 0 ? first : making.block())
  })
}
export interface ContentsThere { readonly field: LongField; readonly paragraphs: readonly Element[] }
export function contentsIn(doc: DocReader): readonly ContentsThere[] {
  return fieldsIn(doc.paragraphs).filter((f) => f.ended && f.name === 'TOC' && !/\\c\s/i.test(f.code)).map((field) => ({ field, paragraphs: field.paragraphs.flatMap((id) => doc.find(id) ?? []) }))
}
export function contentsAt(doc: DocReader, address: string | undefined): ContentsThere | Invalid {
  const all = contentsIn(doc), [only] = all, counted = /^contents\s+(\d+)$/i.exec(address ?? '')
  if (only === undefined) return refuse('invalid', 'There is no table of contents yet. Insert one first')
  if (address === undefined) return all.length === 1 ? only : refuse('invalid', `There are ${all.length} tables of contents. Say which one, such as "contents 2"`)
  if (counted !== null) return all[Number(counted[1]) - 1] ?? refuse('invalid', `There are ${all.length} tables of contents`)
  const at = found(doc, address)
  if (isRefusal(at)) return at
  return all.find((c) => c.field.paragraphs.includes(at.id)) ?? refuse('invalid', `${address} is not in a table of contents`)
}
