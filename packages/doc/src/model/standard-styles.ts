import { element, type Element } from '@office/ooxml'
import { standardStyles, type StandardStyle } from './standard-styles.data.ts'
import type { StyleSheet } from './style-sheet.ts'
import { lineElement, shading, withParagraphStyle, withTextStyle } from './style-input.ts'
import type { Theme } from './theme.ts'
import { put, setting, twips } from './tree.ts'

const filled = (e: Element): readonly Element[] => (e.children.length === 0 ? [] : [e])
export function styleElement(s: StandardStyle, theme: Theme, id = s.id, known: (name: string) => string | undefined = (name) => name): Element {
  let p = withParagraphStyle(element('w:pPr'), s.paragraph ?? {}, theme)
  if (s.tabs !== undefined) p = put(p, element('w:tabs', {}, s.tabs.map(([at, kind, leader]) => element('w:tab', { 'w:val': kind, 'w:leader': leader === 'none' ? undefined : leader, 'w:pos': twips(at) }))))
  if (s.contextual === true) p = put(p, element('w:contextualSpacing'))
  if (s.outline !== undefined) p = put(p, setting('w:outlineLvl', s.outline))
  const based = s.basedOn === undefined ? undefined : known(s.basedOn), next = s.next === undefined ? undefined : known(s.next)
  return element('w:style', { 'w:type': s.kind, 'w:default': s.id === 'Normal' || s.id === 'DefaultParagraphFont' ? '1' : undefined, 'w:styleId': id }, [
    setting('w:name', s.name), based === undefined ? undefined : setting('w:basedOn', based), next === undefined ? undefined : setting('w:next', next), setting('w:uiPriority', s.priority),
    ...(s.id === 'DefaultParagraphFont' ? [element('w:semiHidden'), element('w:unhideWhenUsed')] : []), ...(s.quick === true ? [element('w:qFormat')] : []), ...filled(p), ...filled(withTextStyle(element('w:rPr'), s.text ?? {}, theme)),
  ])
}
export function tableStyles(theme: Theme): readonly Element[] {
  const margins = element('w:tblCellMar', {}, [['w:top', 0], ['w:left', 108], ['w:bottom', 0], ['w:right', 108]].map(([name, width]) => element(String(name), { 'w:w': width, 'w:type': 'dxa' })))
  const roomy = element('w:tblCellMar', {}, [['w:top', 60], ['w:left', 100], ['w:bottom', 60], ['w:right', 100]].map(([name, width]) => element(String(name), { 'w:w': width, 'w:type': 'dxa' })))
  const thin = { colour: { theme: 'accent5', lighter: 0.6 }, width: 0.5 } as const, strong = { colour: { theme: 'accent1' }, width: 1 } as const
  const part = (type: string, children: readonly Element[]): Element => element('w:tblStylePr', { 'w:type': type }, children), bold = element('w:rPr', {}, [element('w:b'), element('w:bCs')])
  return [
    element('w:style', { 'w:type': 'table', 'w:default': '1', 'w:styleId': 'TableNormal' }, [setting('w:name', 'Normal Table'), setting('w:uiPriority', 99), element('w:semiHidden'), element('w:unhideWhenUsed'), element('w:tblPr', {}, [element('w:tblInd', { 'w:w': 0, 'w:type': 'dxa' }), margins])]),
    element('w:style', { 'w:type': 'table', 'w:styleId': 'TableGrid' }, [setting('w:name', 'Table Grid'), setting('w:basedOn', 'TableNormal'), setting('w:uiPriority', 39), element('w:pPr', {}, [element('w:spacing', { 'w:before': 0, 'w:after': 0, 'w:line': 240, 'w:lineRule': 'auto' })]),
      element('w:tblPr', {}, [element('w:tblBorders', {}, ['w:top', 'w:left', 'w:bottom', 'w:right', 'w:insideH', 'w:insideV'].map((name) => lineElement(name, {}, theme)))])]),
    element('w:style', { 'w:type': 'table', 'w:customStyle': '1', 'w:styleId': 'FinanceTable' }, [
      setting('w:name', 'Finance Table'), setting('w:basedOn', 'TableNormal'), setting('w:uiPriority', 40), element('w:qFormat'), element('w:pPr', {}, [element('w:spacing', { 'w:before': 0, 'w:after': 0, 'w:line': 240, 'w:lineRule': 'auto' })]), withTextStyle(element('w:rPr'), { size: 9.5 }, theme),
      element('w:tblPr', {}, [setting('w:tblStyleRowBandSize', 1), element('w:tblBorders', {}, [lineElement('w:top', strong, theme), lineElement('w:bottom', strong, theme), lineElement('w:insideH', thin, theme)]), roomy]),
      part('firstRow', [withTextStyle(element('w:rPr'), { bold: true, colour: { theme: 'light1' } }, theme), element('w:tcPr', {}, [shading(theme, { theme: 'accent1' })])]),
      part('lastRow', [bold, element('w:tcPr', {}, [element('w:tcBorders', {}, [lineElement('w:top', strong, theme)])])]),
      part('firstCol', [bold]), part('band2Horz', [element('w:tcPr', {}, [shading(theme, { theme: 'light2' })])]),
    ]),
  ]
}
export interface NeededStyle { readonly id: string; readonly made: Element | undefined }
export function neededStyle(sheet: StyleSheet, wanted: string): NeededStyle | undefined {
  const s = standardStyles.find((x) => x.id === wanted)
  if (s === undefined) return undefined
  const there = sheet.named(s.name, s.kind) ?? (sheet.style(s.id)?.kind === s.kind ? sheet.style(s.id) : undefined)
  if (there !== undefined) return { id: there.id, made: undefined }
  let id = s.id
  for (let n = 1; sheet.style(id) !== undefined; n++) id = `${s.id}${n}`
  const known = (name: string): string | undefined => { const other = standardStyles.find((x) => x.id === name); return other === undefined ? undefined : name === 'Normal' || name === 'DefaultParagraphFont' ? sheet.standard(other.kind === 'paragraph' ? 'paragraph' : 'character')?.id : sheet.named(other.name, other.kind)?.id }
  return { id, made: styleElement({ ...s, next: undefined }, sheet.theme, id, known) }
}
