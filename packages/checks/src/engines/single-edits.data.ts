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
export const comparedByMeaning: Readonly<Partial<Record<string, readonly May[]>>> = { xlsx: [
  { part: sheet, element: /^worksheet\/sheetData\/row\/c-with-formula(?:\/[fv])?$/ }, { part: /^xl\/workbook\.xml$/, element: /^workbook\/(?:definedNames(?:\/definedName)?|calcPr)$/ }, { part: sheet, element: /^worksheet\/sheetData\/row(?:\/c)?$/, what: /^attribute r$/ },
  { part: /^xl\//, element: /^[a-z]+$/i, what: /^attribute conformance$/ },
  { part: /^xl\/(?:comments[^/]*\.xml|drawings\/[^/]+\.vml|worksheets\/_rels\/[^/]+)$/, element: /^$/, what: /^part added$/ }, { part: sheet, element: /^worksheet\/legacyDrawing$/, what: /^added$/ }, { part: /^xl\/worksheets\/_rels\//, element: /^Relationships\/(?:comments|vmlDrawing)$/, what: /^added$/ },
], docx: [
  { part: story, element: /\/p(?:\/(?:hyperlink|ins|sdt|sdtContent|smartTag|fldSimple))*\/(?:r(?:\/.+)?|proofErr)$/ },
  { part: story, element: /\/p$/, what: /^attribute rsid\w*$/ }, { part: story, element: /\/p\/pPr\/rPr$/, what: /^added$/ },
] }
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
export const judged: readonly { readonly file: string; readonly element: RegExp; readonly part?: string; readonly what?: string; readonly why: string }[] = [
  { file: 'test10.docx', element: /(?:^Relationships|\/p)\/hyperlink/, why: 'The word that was replaced is the whole paragraph, with its link' },
  { file: 'A4.docx', element: /\/r\/rPr\/(?:b|bCs)$/, why: 'The replaced word was half bold. The new one looks like its first letter' },
  { file: 'bug67784.xlsx', element: /^MEANING formulas lost or won$/, why: 'One formula reads another workbook. It is left out of a download, and a note says so' },
  { file: '60825.xlsx', element: /^MEANING sizes$/, why: 'The file names a sheet that has no part. The part is made with the usual height of a row' },
  { file: '60329.docx', element: /^MEANING 2 paragraphs, 1 expected/, why: 'The first text is a footer with two lines, and both are made bold' },
  { file: 'preset-adjustments.docx', element: /^MEANING|^Relationships\/(?:header|footer)$|^$/, why: 'Its header and footer belong to no section, so nobody can see them' },
  { file: 'footer header even.docx', element: /^MEANING 2 paragraphs, 1 expected/, why: 'The first text is a footer with two lines, and both are made bold' },
  { file: 'comment.docx', element: /^MEANING 2 paragraphs, 1 expected/, why: 'The changed words are a heading, and its line in the table of contents changes with it' },
  { file: 'leading-equals.xlsx', element: /\/f$/, why: 'The formulas in the file begin with =, which Excel never writes' },
  { file: '632404333468899776 PFVI_Nutrition.docx', element: /\/r\/rPr\/vertAlign$/, why: 'The raised letters stay raised. Two runs before them became one, so they are found under another number' },
  { file: '00D4EE78301DA16F3BF92631CA9B68E6.xlsx', part: 'xl/charts/chart1.xml', what: 'text', element: /^chartSpace\/chart\/plotArea\/barChart\/ser\/val\/numRef\/numCache\/pt\/v$/, why: 'The chart cache follows the recalculated values' },
  { file: '123233_charts.xlsx', part: 'xl/worksheets/Sheet1.xml', what: 'attribute id', element: /^worksheet\/drawing$/, why: 'The relationships path takes the case of Sheet1. The drawing still points to the same chart' },
  { file: '123233_charts.xlsx', part: 'xl/worksheets/_rels/sheet1.xml.rels', what: 'part gone', element: /^$/, why: 'The relationships path takes the case of Sheet1. The drawing still points to the same chart' },
  { file: '47889.xlsx', part: 'xl/styles.xml', what: 'added', element: /^(?:styleSheet\/borders|styleSheet\/cellStyleXfs|styleSheet\/cellStyles|styleSheet\/cellXfs|styleSheet\/dxfs|styleSheet\/fills|styleSheet\/fonts|styleSheet\/tableStyles)$/, why: 'The first style edit supplies the default records missing from the empty style sheet' },
  { file: '47889.xlsx', part: 'xl/styles.xml', what: 'attribute space', element: /^styleSheet$/, why: 'The first style edit supplies the default records missing from the empty style sheet' },
  { file: '58760.xlsx', part: 'xl/worksheets/sheet1.xml', what: 'text', element: /^worksheet\/sheetData$/, why: 'The empty sheetData loses its whitespace when the first row is added' },
  { file: '60825.xlsx', part: 'docProps/app.xml', what: 'gone', element: /^(?:Properties\/HeadingPairs|Properties\/TitlesOfParts)$/, why: 'A sheet named in the workbook has no part. Saving creates it, links it and drops the stale sheet counts' },
  { file: '60825.xlsx', part: 'docProps/core.xml', what: 'text', element: /^coreProperties\/modified$/, why: 'The repair on save updates the modification time' },
  { file: '60825.xlsx', part: 'xl/_rels/workbook.xml.rels', what: 'added', element: /^Relationships\/worksheet$/, why: 'A sheet named in the workbook has no part. Saving creates it, links it and drops the stale sheet counts' },
  { file: '60825.xlsx', part: 'xl/workbook.xml', what: 'attribute id', element: /^workbook\/sheets\/sheet$/, why: 'A sheet named in the workbook has no part. Saving creates it, links it and drops the stale sheet counts' },
  { file: '60825.xlsx', part: 'xl/worksheets/sheet2.xml', what: 'part added', element: /^$/, why: 'A sheet named in the workbook has no part. Saving creates it, links it and drops the stale sheet counts' },
  { file: 'Bug66263-paragraph.docx', part: 'word/_rels/document.xml.rels', what: 'part gone', element: /^$/, why: 'The relationships part was empty' },
  { file: 'Bug66263-table.docx', part: 'word/_rels/document.xml.rels', what: 'part gone', element: /^$/, why: 'The relationships part was empty' },
  { file: 'Comment025.docx', part: 'word/document.xml', what: 'moved', element: /^document\/body\/p\/hyperlink$/, why: 'The same link moves as the edited runs are regrouped' },
  { file: 'FormulaEvalTestData_Copy.xlsx', part: 'docProps/core.xml', what: 'text', element: /^coreProperties\/modified$/, why: 'The repair on save updates the modification time' },
  { file: 'FormulaEvalTestData_Copy.xlsx', part: 'xl/comments1.xml', what: 'added', element: /^(?:comments\/authors\/author|comments\/commentList\/comment)$/, why: 'Saving writes calculation notes with their authors and shapes and updates the row spans' },
  { file: 'FormulaEvalTestData_Copy.xlsx', part: 'xl/drawings/vmlDrawing1.vml', what: 'added', element: /^xml\/shape$/, why: 'Saving writes calculation notes with their authors and shapes and updates the row spans' },
  { file: 'FormulaEvalTestData_Copy.xlsx', part: 'xl/drawings/vmlDrawing1.vml', what: 'attribute style', element: /^xml\/shape$/, why: 'Saving writes calculation notes with their authors and shapes and updates the row spans' },
  { file: 'FormulaEvalTestData_Copy.xlsx', part: 'xl/worksheets/sheet1.xml', what: 'attribute spans', element: /^worksheet\/sheetData\/row$/, why: 'Saving writes calculation notes with their authors and shapes and updates the row spans' },
  { file: 'FormulaEvalTestData_Copy.xlsx', part: 'xl/worksheets/sheet3.xml', what: 'attribute spans', element: /^worksheet\/sheetData\/row$/, why: 'Saving writes calculation notes with their authors and shapes and updates the row spans' },
  { file: 'MCExecl.xlsx', part: 'xl/sharedStrings.xml', what: 'attribute PreserveAttributes', element: /^sst\/si\/placeholder$/, why: 'The markup compatibility attributes use the rewritten namespace prefix' },
  { file: 'MCExecl.xlsx', part: 'xl/sharedStrings.xml', what: 'attribute ProcessContent', element: /^sst\/si\/placeholder$/, why: 'The markup compatibility attributes use the rewritten namespace prefix' },
  { file: 'Outreach_Toolkit_2007_After_the_Flood_Fact_Sheet[1].docx', part: 'word/document.xml', what: 'moved', element: /^document\/body\/p\/hyperlink$/, why: 'The link is counted as moved when the text runs change' },
  { file: 'Strict01.docx', part: 'word/document.xml', what: 'attribute conformance', element: /^document$/, why: 'Saving in transitional form removes strict conformance and the strict table style flags' },
  { file: 'Strict01.docx', part: 'word/document.xml', what: 'gone', element: /^document\/body\/(?:sdt\/sdtContent\/)?tbl\/(?:sdt\/sdtContent\/)?tr\/(?:trPr|tc\/(?:tcPr|(?:sdt\/sdtContent\/)?p\/pPr))\/cnfStyle$/, why: 'Saving in transitional form removes strict conformance and the strict table style flags' },
  { file: 'bug60858.xlsx', part: 'xl/worksheets/sheet1.xml', what: 'attribute ref', element: /^worksheet\/dimension$/, why: 'Saving recomputes the used range from the cells' },
  { file: 'bug67784.xlsx', part: 'docProps/core.xml', what: 'text', element: /^coreProperties\/modified$/, why: 'The repair on save updates the modification time' },
  { file: 'bug67784.xlsx', part: 'xl/worksheets/sheet1.xml', what: 'attribute s', element: /^worksheet\/sheetData\/row\/c$/, why: 'An external formula becomes a marked value with a note about the missing workbook' },
  { file: 'bug67784.xlsx', part: 'xl/worksheets/sheet1.xml', what: 'attribute t', element: /^worksheet\/sheetData\/row\/c$/, why: 'An external formula becomes a marked value with a note about the missing workbook' },
  { file: 'bug67784.xlsx', part: 'xl/worksheets/sheet1.xml', what: 'gone', element: /^worksheet\/sheetData\/row\/c\/f$/, why: 'An external formula becomes a marked value with a note about the missing workbook' },
  { file: 'bug67784.xlsx', part: 'xl/worksheets/sheet1.xml', what: 'text', element: /^worksheet\/sheetData\/row\/c\/v$/, why: 'An external formula becomes a marked value with a note about the missing workbook' },
  { file: 'comment.docx', part: 'word/document.xml', what: 'attribute anchor', element: /^document\/body\/p\/hyperlink$/, why: 'The contents link follows the renamed heading' },
  { file: 'endnote.docx', element: /^MEANING 2 paragraphs, 1 expected$/, why: 'Both the heading and its table of contents entry follow the text edit' },
  { file: 'endnote.docx', part: 'word/document.xml', what: 'attribute anchor', element: /^document\/body\/p\/hyperlink$/, why: 'Both the heading and its table of contents entry follow the text edit' },
  { file: 'footnote.docx', element: /^MEANING 2 paragraphs, 1 expected$/, why: 'Both the heading and its table of contents entry follow the text edit' },
  { file: 'footnote.docx', part: 'word/document.xml', what: 'attribute anchor', element: /^document\/body\/p\/hyperlink$/, why: 'Both the heading and its table of contents entry follow the text edit' },
  { file: 'headerPic.docx', part: 'word/document.xml', what: 'gone', element: /^document\/body\/p\/pPr$/, why: 'Inserting the paragraph fills the empty paragraph at the end' },
  { file: 'mcdoc.docx', part: 'word/document.xml', what: 'attribute PreserveAttributes', element: /^document\/body\/p\/pPr$/, why: 'The preserved attribute uses the rewritten namespace prefix' },
  { file: 'right-to-left.xlsx', part: 'xl/workbook.xml', what: 'attribute firstSheet', element: /^workbook\/bookViews\/workbookView$/, why: 'Adding a sheet updates the first visible tab' },
  { file: 'stress014.docx', part: 'word/document.xml', what: 'attribute ContentType', element: /^its type$/, why: 'The main part gets the document content type' },
  { file: 'style-alternate-content.xlsx', part: 'xl/styles.xml', what: 'added', element: /^styleSheet\/dxfs\/dxf$/, why: 'The style writer saves the selected branch of AlternateContent' },
  { file: 'style-alternate-content.xlsx', part: 'xl/styles.xml', what: 'gone', element: /^(?:styleSheet\/cellXfs\/AlternateContent|styleSheet\/dxfs\/AlternateContent|styleSheet\/fonts\/AlternateContent)$/, why: 'The style writer saves the selected branch of AlternateContent' },
  { file: 'text-orientation.pptx', part: 'ppt/slides/slide1.xml', what: 'attribute rot', element: /^sld\/cSld\/spTree\/sp\/spPr\/xfrm$/, why: 'Moving the shape omits its zero rotation' },
  { file: 'unicode-path.docx', part: 'zip-test-additional-file', what: 'attribute ContentType', element: /^its type$/, why: 'The extra part gets an explicit content type' },
  { file: 'xlookup.xlsx', part: 'xl/workbook.xml', what: 'attribute firstSheet', element: /^workbook\/bookViews\/workbookView$/, why: 'Adding a sheet updates the first visible tab' },
]
