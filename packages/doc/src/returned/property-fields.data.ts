import type { ParagraphFormat } from '../model/paragraph-format.ts'
import type { RunFormat } from '../model/run-format.ts'

export const runFields: ReadonlyMap<string, readonly (keyof RunFormat)[]> = new Map<string, readonly (keyof RunFormat)[]>([
  ['w:rFonts', ['font']], ['w:b', ['bold']], ['w:i', ['italic']], ['w:caps', ['caps']], ['w:smallCaps', ['smallCaps']], ['w:strike', ['strike']], ['w:dstrike', ['doubleStrike']], ['w:vanish', ['hidden']], ['w:color', ['colour']],
  ['w:spacing', ['spacing']], ['w:w', ['stretch']], ['w:kern', ['kerning']], ['w:position', ['position']], ['w:sz', ['size']], ['w:highlight', ['highlight']], ['w:u', ['underline', 'underlineColour']], ['w:bdr', ['box']], ['w:shd', ['fill']], ['w:vertAlign', ['raised']], ['w:rtl', ['rightToLeft']],
])
export const paragraphFields: ReadonlyMap<string, readonly (keyof ParagraphFormat)[]> = new Map<string, readonly (keyof ParagraphFormat)[]>([
  ['w:keepNext', ['keepNext']], ['w:keepLines', ['keepLines']], ['w:pageBreakBefore', ['pageBreakBefore']], ['w:widowControl', ['widows']], ['w:pBdr', ['borders']], ['w:shd', ['fill']], ['w:tabs', ['tabs']], ['w:suppressAutoHyphens', ['noHyphens']], ['w:bidi', ['rightToLeft']],
  ['w:snapToGrid', ['snaps']], ['w:spacing', ['before', 'after', 'beforeAuto', 'afterAuto', 'line', 'lineRule']], ['w:ind', ['left', 'right', 'first']], ['w:contextualSpacing', ['contextual']], ['w:jc', ['align']], ['w:outlineLvl', ['outline']],
])
export const together: ReadonlyMap<string, readonly string[]> = new Map([['w:b', ['w:bCs']], ['w:i', ['w:iCs']], ['w:sz', ['w:szCs']]])
export const writtenByOffice: ReadonlySet<string> = new Set([
  'w:lang', 'w:noProof', 'w:webHidden', 'w:bCs', 'w:iCs', 'w:szCs', 'w:cs', 'w:cnfStyle', 'w:divId', 'w:rPr', 'w:sectPr', 'w:ins', 'w:del', 'w:moveFrom', 'w:moveTo', 'w:rsid', 'w:tblLook', 'w:wBefore', 'w:wAfter', 'w:docGrid', 'w:printerSettings', 'w:formProt', 'w:noEndnote', 'w:rtlGutter', 'w:hideMark', 'w:headers',
  'w:specVanish', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:adjustRightInd', 'w:rsid', 'w:headerReference', 'w:footerReference', 'w:tblStyleRowBandSize', 'w:tblStyleColBandSize',
])
export const onUnlessSaid: ReadonlySet<string> = new Set(['w:widowControl', 'w:snapToGrid', 'w:kinsoku', 'w:wordWrap', 'w:overflowPunct'])
export const usualSettings: ReadonlyMap<string, string> = new Map([
  ['w:tblLayout', 'w:type=autofit'], ['w:textAlignment', 'auto'], ['w:textDirection', 'lrTb'], ['w:vAlign', 'top'], ['w:jc', 'left'], ['w:tblInd', 'w:w=0'], ['w:type', 'nextPage'], ['w:cols', 'w:space=720'], ['w:tblOverlap', 'overlap'], ['w:framePr', ''], ['w:shd', 'w:fill=AUTO'], ['w:footnotePr', 'w:numFmt(decimal)'], ['w:endnotePr', 'w:numFmt(lowerRoman)'],
])
export const trackedFormats: ReadonlySet<string> = new Set(['w:rPrChange', 'w:pPrChange', 'w:sectPrChange', 'w:tblPrChange', 'w:trPrChange', 'w:tcPrChange', 'w:cellIns', 'w:cellDel', 'w:cellMerge'])
