import type { DocReader } from '../model/doc.ts'

export interface StyleLook { readonly font: string; readonly size: number; readonly bold: boolean; readonly italic: boolean; readonly colour: string | undefined; readonly before: number; readonly after: number; readonly level: number | undefined; readonly numbered: boolean }
export function styleLook({ formatting: { sheet } }: DocReader, name: string): StyleLook | undefined {
  const style = sheet.all.find((s) => s.kind === 'paragraph' && s.name.toLowerCase() === name.toLowerCase())
  if (style === undefined) return undefined
  const { run, paragraph } = sheet.layers(style.id), { defaults } = sheet
  const font = run.font ?? defaults.run.font ?? sheet.theme.minor.latin, outline = paragraph.outline
  return { font, size: run.size ?? defaults.run.size ?? 10, bold: run.bold ?? false, italic: run.italic ?? false, colour: run.colour ?? undefined, before: paragraph.before ?? defaults.paragraph.before ?? 0, after: paragraph.after ?? defaults.paragraph.after ?? 0, level: outline === undefined ? undefined : outline + 1, numbered: paragraph.list !== undefined }
}
const hidden = /^(?:default paragraph font|footnote reference|endnote reference|comment reference|annotation reference|page number|line number|hyperlink|followedhyperlink|placeholder text|.* char)$/i
export const characterStyles = ({ formatting: { sheet } }: DocReader): readonly string[] => sheet.all.filter((s) => s.kind === 'character' && s.shown && !s.standard && !hidden.test(s.name)).map((s) => s.name).slice(0, 24)
