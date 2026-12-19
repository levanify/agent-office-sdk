import type { May } from './kept-parts.ts'

export const touchings = ['nothing', 'a typed cell', 'the look of a cell', 'a new sheet', 'the words of a shape', 'the place of a shape', 'a new slide', 'the words of a paragraph', 'the look of words', 'a new paragraph'] as const
export type Touching = (typeof touchings)[number]
const signature: readonly May[] = [{ part: /^_xmlsignatures\//, element: /^/, what: /^part gone$/ }, { part: /^_rels\/\.rels$/, element: /^Relationships\/origin$/, what: /^gone$/ }]
const counts: readonly May[] = [{ part: /^docProps\/app\.xml$/, element: /^Properties\/(?:HeadingPairs|TitlesOfParts|Slides|Words|Paragraphs|Notes|HiddenSlides)$/, what: /^gone$/ }]
const inDeck = [...signature, ...counts], slide = /^ppt\/slides\/[^/]+\.xml$/, story = /^word\/(?:document\d*|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$/
const fitted: May = { part: slide, element: /\/bodyPr\/normAutofit$/, what: /^attribute (?:fontScale|lnSpcReduction)$/, inOne: 'sp' }
const properties: readonly May[] = [{ part: /^docProps\/core\.xml$/, element: /^coreProperties\/modified$/, what: /^(?:text|added)$/ }, { part: /^xl\/worksheets\/[^/]+\.xml$/, element: /^worksheet\/sheetData\/row\/c-with-formula(?:\/v)?$/, what: /^(?:text|added|attribute t)$/ }, { part: /^xl\/calcChain\.xml$/, element: /^$/, what: /^part gone$/ }, { part: /^xl\/_rels\/workbook\.xml\.rels$/, element: /^Relationships\/calcChain$/, what: /^gone$/ }, { part: /^xl\/worksheets\/[^/]+\.xml$/, element: /^worksheet\/dimension$/, what: /^(?:added|attribute ref)$/ }, { part: /^xl\/worksheets\/[^/]+\.xml$/, element: /^worksheet\/sheetData\/row$/, what: /^attribute spans$/ }, { part: /^docProps\/app\.xml$/, element: /^Properties\/(?:HeadingPairs|TitlesOfParts)$/, what: /^gone$/ }]
const sheet = /^xl\/worksheets\/[^/]+\.xml$/, aCell: readonly May[] = [...signature, ...properties,
  { part: sheet, element: /^worksheet\/sheetData\/row$/, what: /^added$/ }, { part: sheet, element: /^worksheet\/sheetData\/row\/c$/, what: /^added$/ },
]
const tabInRun: May = { part: /^word\/document\.xml$/, element: /\/p\/r\/tab$/, what: /^added$/, inOne: 'p' }
const inWord: readonly May[] = [...signature, { part: /^word\/document\.xml$/, element: /\/lastRenderedPageBreak$/, what: /^gone$/ }, { part: /^docProps\/core\.xml$/, element: /^coreProperties\/modified$/ }, { part: /^word\/comments\.xml$/, element: /^comments\/comment$/, what: /^moved$/ }, { part: /^word\/media\//, element: /^$/, what: /^part gone$/ }, { part: /^word\/_rels\/document\.xml\.rels$/, element: /^Relationships\/image$/, what: /^gone$/ }]
const marks: May = { part: story, element: /\/p\/(?:bookmark|commentRange)(?:Start|End)$/, what: /^moved$/, inOne: 'p' }, contents: May = { part: story, element: /\/p\/hyperlink\/r(?:\/(?:fldChar|t))?$/ }
const run = /\/p\/(?:(?:hyperlink|ins|sdt|sdtContent|smartTag|fldSimple)\/)*r(?:\/(?:t|rPr|rPr\/rFonts|commentReference))?$/
export const mayChange: Readonly<Record<Touching, readonly May[]>> = {
  'nothing': [{ part: /^word\/comments\.xml$/, element: /^comments\/comment$/, what: /^moved$/ }],
  'a typed cell': [...aCell, { part: /^xl\/tables\/[^/]+\.xml$/, element: /^table(?:\/autoFilter)?$/, what: /^attribute ref$/ }, { part: /^xl\/sharedStrings\.xml$/, element: /^$/, what: /^part added$/ }, { part: /^xl\/_rels\/workbook\.xml\.rels$/, element: /^Relationships\/sharedStrings$/, what: /^added$/ }, { part: /^xl\/sharedStrings\.xml$/, element: /^sst$/, what: /^attribute (?:count|uniqueCount)$/ }, { part: /^xl\/sharedStrings\.xml$/, element: /^sst\/si$/, what: /^added$/ }],
  'the look of a cell': [...aCell, { part: /^xl\/styles\.xml$/, element: /^$/, what: /^part added$/ }, { part: /^xl\/_rels\/workbook\.xml\.rels$/, element: /^Relationships\/styles$/, what: /^added$/ }, { part: /^xl\/styles\.xml$/, element: /^styleSheet\/(?:numFmts|fonts|fills|borders|cellXfs)$/, what: /^(?:added|attribute count)$/ }, { part: /^xl\/styles\.xml$/, element: /^styleSheet\/(?:numFmts\/numFmt|fonts\/font|fills\/fill|borders\/border|cellXfs\/xf)$/, what: /^added$/ }],
  'a new sheet': [...signature, ...properties, { part: /^xl\/volatileDependencies\.xml$/, element: /^$/, what: /^part gone$/ }, { part: /^xl\/_rels\/workbook\.xml\.rels$/, element: /^Relationships\/volatileDependencies$/, what: /^gone$/ }, { part: /^xl\/worksheets\/[^/]+\.xml$/, element: /^$/, what: /^part added$/ }, { part: /^xl\/_rels\/workbook\.xml\.rels$/, element: /^Relationships\/worksheet$/, what: /^added$/ }, { part: /^xl\/workbook\.xml$/, element: /^workbook\/sheets\/sheet$/, what: /^added$/ }],
  'the words of a shape': [...inDeck, { part: slide, element: /\/txBody\/p(?:\/(?:r|br)(?:\/t)?)?$/, inOne: 'sp' }, { part: slide, element: /\/sp\/spPr\/xfrm\/(?:ext|off)$/, what: /^attribute c?[xy]$/, inOne: 'sp' }, fitted],
  'the place of a shape': [...inDeck, { part: slide, element: /\/(?:sp|pic|graphicFrame|grpSp)\/(?:(?:spPr|grpSpPr)\/)?xfrm(?:\/off)?$/, what: /^(?:added|attribute [xy])$/ }, { part: slide, element: /\/cxnSp\/spPr\/xfrm(?:\/(?:off|ext))?$/, what: /^attribute (?:c?[xy]|flip[HV])$/ }, fitted],
  'a new slide': [...inDeck, { part: /^ppt\/slides\/(?:_rels\/)?[^/]+$|^customXml\/(?:_rels\/)?[^/]+$/, element: /^/, what: /^part added$/ }, { part: /^ppt\/_rels\/presentation\.xml\.rels$/, element: /^Relationships\/(?:slide|customXml)$/, what: /^added$/ }, { part: /^ppt\/presentation\.xml$/, element: /\/sldIdLst(?:\/sldId)?$/, what: /^added$/ }],
  'the words of a paragraph': [...inWord, tabInRun, marks, contents, { part: story, element: run, inOne: 'p' }],
  'the look of words': [...inWord, tabInRun, marks, contents, { part: story, element: run, inOne: 'p' }, { part: story, element: /\/p\/(?:pPr|(?:.*\/)?rPr)(?:\/(?:rPr|b|bCs))*$/, what: /^(?:added|attribute val)$/, inOne: 'p' }],
  'a new paragraph': [...inWord, { part: story, element: /\/body\/p$/, what: /^(?:added|attribute rsid\w*)$/ }, { part: story, element: /\/body\/p\/r$/, what: /^added$/ }],
}
export const judged: readonly { readonly file: string; readonly element: RegExp; readonly why: string }[] = [
  { file: 'test10.docx', element: /(?:^Relationships|\/p)\/hyperlink/, why: 'The word that was replaced is the whole paragraph, with its link' },
  { file: 'A4.docx', element: /\/r\/rPr\/(?:b|bCs)$/, why: 'The replaced word was half bold. The new one looks like its first letter' },
  { file: 'bug67784.xlsx', element: /^MEANING formulas lost or won$/, why: 'One formula reads another workbook. It is left out of a download, and a note says so' },
  { file: '60825.xlsx', element: /^MEANING sizes$/, why: 'The file names a sheet that has no part. The part is made with the usual height of a row' },
  { file: 'leading-equals.xlsx', element: /\/f$/, why: 'The formulas in the file begin with =, which Excel never writes' },
  { file: '632404333468899776 PFVI_Nutrition.docx', element: /\/r\/rPr\/vertAlign$/, why: 'The raised letters stay raised. Two runs before them became one, so they are found under another number' },
]
