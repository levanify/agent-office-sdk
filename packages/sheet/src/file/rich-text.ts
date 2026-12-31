import { ownData } from '@office/core'
import { attribute, child, childrenOf, element, numberAt, textOf, type Element } from '@office/ooxml'
import { RichText, type FontChange } from '../model/cell.ts'
import type { Theme } from '../model/workbook.ts'
import { plainColour } from '../model/plain-colour.ts'
import { readColour } from './colours.ts'
import { readEscaped, writeEscaped } from './escaped-text.ts'
import { flagIn } from './read-styles.ts'
const readRichText = ownData(RichText)

export interface FileText {
  readonly text: string
  readonly rich: RichText | undefined
}

function readRunFont(e: Element, theme: Theme): unknown {
  const under = child(e, 'u'),
    kind = attribute(under, 'val') ?? 'single',
    raised = attribute(child(e, 'vertAlign'), 'val'),
    colour = plainColour(readColour(child(e, 'color')), theme),
    name = attribute(child(e, 'rFont'), 'val'),
    size = numberAt(child(e, 'sz'), 'val')
  return {
    ...(name === undefined ? {} : { name }),
    ...(size === undefined ? {} : { size }),
    ...(flagIn(e, 'b') ? { bold: true } : {}),
    ...(flagIn(e, 'i') ? { italic: true } : {}),
    ...(flagIn(e, 'strike') ? { strike: true } : {}),
    ...(under === undefined || kind === 'none' ? {} : { underline: kind.startsWith('double') ? 'double' : 'single' }),
    ...(colour === undefined ? {} : { colour }),
    ...(raised === 'superscript' || raised === 'subscript' ? { raised } : {}),
  }
}
export function readText(holder: Element, theme: Theme): FileText {
  const runs = childrenOf(holder, 'r')
  if (runs.length === 0) return { text: readEscaped(textOf(child(holder, 't'))), rich: undefined }
  const parts = runs.map((r) => {
    const font = child(r, 'rPr')
    return {
      text: readEscaped(textOf(child(r, 't'))),
      ...(font === undefined ? {} : { font: readRunFont(font, theme) }),
    }
  })
  return { text: parts.map((p) => p.text).join(''), rich: readRichText(parts) }
}

const flag = (name: string, on: boolean | undefined): Element | undefined => (on === true ? element(name) : undefined)
const given = (name: string, val: string | number | undefined): Element | undefined =>
  val === undefined ? undefined : element(name, { val })
const writeRunFont = (font: FontChange): Element =>
  element('rPr', {}, [
    given('rFont', font.name),
    flag('b', font.bold),
    flag('i', font.italic),
    flag('strike', font.strike),
    font.colour === undefined
      ? undefined
      : element('color', { rgb: `FF${font.colour.replace('#', '').slice(-6).toUpperCase()}` }),
    given('sz', font.size),
    font.underline === undefined ? undefined : element('u', font.underline === 'single' ? {} : { val: font.underline }),
    font.raised === undefined || font.raised === 'none' ? undefined : element('vertAlign', { val: font.raised }),
  ])
export function writtenText(text: string): Element {
  const spaced = /^[\s]|[\s]$|\n|\t| {2}/.test(text)
  return element('t', { 'xml:space': spaced ? 'preserve' : undefined }, text === '' ? [] : [writeEscaped(text)])
}
export const writeRich = (rich: RichText): readonly Element[] =>
  rich
    .filter((run) => run.text !== '')
    .map((run) =>
      element('r', {}, [run.font === undefined ? undefined : writeRunFont(run.font), writtenText(run.text)]),
    )
export const writeText = (name: string, { text, rich }: FileText): Element =>
  element(name, {}, rich === undefined || text === '' ? [writtenText(text)] : writeRich(rich))
