import type { ColourInput, ParagraphStyleInput, TextStyleInput } from './style-input.ts'

export interface StandardStyle {
  readonly id: string
  readonly name: string
  readonly kind: 'paragraph' | 'character'
  readonly basedOn?: string
  readonly next?: string | undefined
  readonly priority: number
  readonly quick?: true
  readonly outline?: number
  readonly tabs?: readonly (readonly [number, 'center' | 'right', 'none' | 'dot'])[]
  readonly contextual?: true
  readonly paragraph?: ParagraphStyleInput
  readonly text?: TextStyleInput
}
const navy: Readonly<ColourInput> = { theme: 'accent1' }, ink: Readonly<ColourInput> = { theme: 'dark2' }, grey: Readonly<ColourInput> = { theme: 'accent5' }
export const standardStyles: readonly StandardStyle[] = [
  { id: 'Normal', name: 'Normal', kind: 'paragraph', priority: 0, quick: true },
  { id: 'Heading1', name: 'heading 1', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 9, quick: true, outline: 0, paragraph: { spaceBefore: 24, spaceAfter: 8, lineSpacing: 1.05, keepWithNext: true, keepLinesTogether: true }, text: { font: 'heading', size: 18, bold: true, colour: ink } },
  { id: 'Heading2', name: 'heading 2', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 9, quick: true, outline: 1, paragraph: { spaceBefore: 18, spaceAfter: 6, lineSpacing: 1.05, keepWithNext: true, keepLinesTogether: true }, text: { font: 'heading', size: 14, bold: true, colour: navy } },
  { id: 'Heading3', name: 'heading 3', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 9, quick: true, outline: 2, paragraph: { spaceBefore: 14, spaceAfter: 4, lineSpacing: 1.05, keepWithNext: true, keepLinesTogether: true }, text: { font: 'heading', size: 11.5, bold: true, colour: ink } },
  { id: 'Heading4', name: 'heading 4', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 9, outline: 3, paragraph: { spaceBefore: 12, spaceAfter: 3, keepWithNext: true, keepLinesTogether: true }, text: { font: 'heading', size: 10.5, bold: true, colour: grey } },
  { id: 'Heading5', name: 'heading 5', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 9, outline: 4, paragraph: { spaceBefore: 10, spaceAfter: 2, keepWithNext: true, keepLinesTogether: true }, text: { font: 'heading', italic: true, colour: ink } },
  { id: 'Heading6', name: 'heading 6', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 9, outline: 5, paragraph: { spaceBefore: 10, spaceAfter: 2, keepWithNext: true, keepLinesTogether: true }, text: { font: 'heading', italic: true, colour: grey } },
  { id: 'Title', name: 'Title', kind: 'paragraph', basedOn: 'Normal', next: 'Subtitle', priority: 10, quick: true, paragraph: { spaceBefore: 0, spaceAfter: 6, lineSpacing: 1, keepWithNext: true, keepLinesTogether: true }, text: { font: 'heading', size: 28, bold: true, colour: ink, spacing: -0.2 } },
  { id: 'Subtitle', name: 'Subtitle', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 11, quick: true, paragraph: { spaceBefore: 0, spaceAfter: 20, lineSpacing: 1.15 }, text: { size: 13, colour: grey } },
  { id: 'ListParagraph', name: 'List Paragraph', kind: 'paragraph', basedOn: 'Normal', priority: 34, quick: true, contextual: true, paragraph: { indent: 18 } },
  { id: 'Quote', name: 'Quote', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 29, quick: true, paragraph: { indent: 22, spaceBefore: 8, spaceAfter: 12 }, text: { italic: true, colour: grey } },
  { id: 'Caption', name: 'caption', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 35, quick: true, paragraph: { spaceBefore: 4, spaceAfter: 10, lineSpacing: 1 }, text: { size: 9, bold: true, colour: grey } },
  { id: 'TOCHeading', name: 'TOC Heading', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 39, quick: true, paragraph: { spaceBefore: 0, spaceAfter: 10, keepWithNext: true }, text: { font: 'heading', size: 18, bold: true, colour: ink } },
  { id: 'TOC1', name: 'toc 1', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 39, tabs: [[451, 'right', 'dot']], paragraph: { indent: 0, spaceBefore: 6, spaceAfter: 3 }, text: { bold: true } },
  { id: 'TOC2', name: 'toc 2', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 39, tabs: [[451, 'right', 'dot']], paragraph: { indent: 14, spaceBefore: 0, spaceAfter: 3 } },
  { id: 'TOC3', name: 'toc 3', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 39, tabs: [[451, 'right', 'dot']], paragraph: { indent: 28, spaceBefore: 0, spaceAfter: 3 } },
  { id: 'TOC4', name: 'toc 4', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 39, tabs: [[451, 'right', 'dot']], paragraph: { indent: 42, spaceBefore: 0, spaceAfter: 3 } },
  { id: 'TOC5', name: 'toc 5', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 39, tabs: [[451, 'right', 'dot']], paragraph: { indent: 56, spaceBefore: 0, spaceAfter: 3 } },
  { id: 'TOC6', name: 'toc 6', kind: 'paragraph', basedOn: 'Normal', next: 'Normal', priority: 39, tabs: [[451, 'right', 'dot']], paragraph: { indent: 70, spaceBefore: 0, spaceAfter: 3 } },
  { id: 'Header', name: 'header', kind: 'paragraph', basedOn: 'Normal', priority: 99, tabs: [[225.5, 'center', 'none'], [451, 'right', 'none']], paragraph: { spaceBefore: 0, spaceAfter: 0, lineSpacing: 1 }, text: { size: 9, colour: grey } },
  { id: 'Footer', name: 'footer', kind: 'paragraph', basedOn: 'Normal', priority: 99, tabs: [[225.5, 'center', 'none'], [451, 'right', 'none']], paragraph: { spaceBefore: 0, spaceAfter: 0, lineSpacing: 1 }, text: { size: 9, colour: grey } },
  { id: 'FootnoteText', name: 'footnote text', kind: 'paragraph', basedOn: 'Normal', priority: 99, paragraph: { spaceBefore: 0, spaceAfter: 2, lineSpacing: 1 }, text: { size: 8.5 } },
  { id: 'DefaultParagraphFont', name: 'Default Paragraph Font', kind: 'character', priority: 1 },
  { id: 'FootnoteReference', name: 'footnote reference', kind: 'character', basedOn: 'DefaultParagraphFont', priority: 99, text: { raised: 'super' } },
  { id: 'Hyperlink', name: 'Hyperlink', kind: 'character', basedOn: 'DefaultParagraphFont', priority: 99, text: { colour: { theme: 'hyperlink' }, underline: true } },
  { id: 'Strong', name: 'Strong', kind: 'character', basedOn: 'DefaultParagraphFont', priority: 22, quick: true, text: { bold: true } },
  { id: 'Emphasis', name: 'Emphasis', kind: 'character', basedOn: 'DefaultParagraphFont', priority: 20, quick: true, text: { italic: true } },
]
