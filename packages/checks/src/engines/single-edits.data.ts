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
const run = /\/p\/(?:(?:hyperlink|ins|sdt|sdtContent|smartTag|fldSimple)\/)*r(?:\/(?:t|rPr))?$/
export const mayChange: Readonly<Record<Touching, readonly May[]>> = {
  'nothing': [],
  'a typed cell': [...aCell, { part: /^xl\/sharedStrings\.xml$/, element: /^$/, what: /^part added$/ }, { part: /^xl\/_rels\/workbook\.xml\.rels$/, element: /^Relationships\/sharedStrings$/, what: /^added$/ }, { part: /^xl\/sharedStrings\.xml$/, element: /^sst$/, what: /^attribute (?:count|uniqueCount)$/ }, { part: /^xl\/sharedStrings\.xml$/, element: /^sst\/si$/, what: /^added$/ }],
  'the look of a cell': [...aCell, { part: /^xl\/styles\.xml$/, element: /^styleSheet\/(?:numFmts|fonts|fills|borders|cellXfs)$/, what: /^(?:added|attribute count)$/ }, { part: /^xl\/styles\.xml$/, element: /^styleSheet\/(?:numFmts\/numFmt|fonts\/font|fills\/fill|borders\/border|cellXfs\/xf)$/, what: /^added$/ }],
  'a new sheet': [...signature, ...properties, { part: /^xl\/worksheets\/[^/]+\.xml$/, element: /^$/, what: /^part added$/ }, { part: /^xl\/_rels\/workbook\.xml\.rels$/, element: /^Relationships\/worksheet$/, what: /^added$/ }, { part: /^xl\/workbook\.xml$/, element: /^workbook\/sheets\/sheet$/, what: /^added$/ }],
  'the words of a shape': [...inDeck, { part: slide, element: /\/txBody\/p(?:\/(?:r|br)(?:\/t)?)?$/, inOne: 'sp' }, { part: slide, element: /\/sp\/spPr\/xfrm\/(?:ext|off)$/, what: /^attribute c?[xy]$/, inOne: 'sp' }, fitted],
  'the place of a shape': [...inDeck, { part: slide, element: /\/(?:sp|pic|graphicFrame|grpSp)\/(?:(?:spPr|grpSpPr)\/)?xfrm(?:\/off)?$/, what: /^(?:added|attribute [xy])$/ }, fitted],
  'a new slide': [...inDeck, { part: /^ppt\/slides\/(?:_rels\/)?[^/]+$|^customXml\/(?:_rels\/)?[^/]+$/, element: /^/, what: /^part added$/ }, { part: /^ppt\/_rels\/presentation\.xml\.rels$/, element: /^Relationships\/(?:slide|customXml)$/, what: /^added$/ }, { part: /^ppt\/presentation\.xml$/, element: /\/sldIdLst(?:\/sldId)?$/, what: /^added$/ }],
  'the words of a paragraph': [...signature, { part: story, element: run, inOne: 'p' }],
  'the look of words': [...signature, { part: story, element: run, inOne: 'p' }, { part: story, element: /\/p\/(?:pPr|(?:.*\/)?rPr)(?:\/(?:rPr|b|bCs))*$/, what: /^(?:added|attribute val)$/, inOne: 'p' }],
  'a new paragraph': [...signature, { part: story, element: /\/body\/p$/, what: /^(?:added|attribute rsid\w*)$/ }, { part: story, element: /\/body\/p\/r$/, what: /^added$/ }],
}
