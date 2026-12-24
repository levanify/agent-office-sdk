import {
  AllowedNames,
  chartDecisions,
  chartStyleDecisions,
  diagramDecisions,
  drawingDecisions,
  newChartDecisions,
  textForAll,
  type NameDecisions,
} from '@office/ooxml'
import { language } from './proof-language.ts'

const drawingNumber = /^(?:\d{1,10}|x[a-zA-Z0-9]{1,40})$/
const number = /^(?:-?\d{1,12}|[xudh]\w{1,40})$/,
  idLike = /^[-\w.:{}+]{1,64}$/,
  styleId = /^[^\n]{1,253}$/,
  colour = /^(?:auto|[0-9a-f]{6})$/i,
  font = /^[^\n]{0,64}$/,
  measure = /^-?[\d.]+(?:%|[a-z]{2})?$/i,
  oneSign = /^.{0,2}$/su,
  relation = /^[-\w.]{1,64}$/
const oldNumbers = /^[-\d.,% ]*(?:(?:pt|in|cm|mm|px|f|emu|fd)[-\d.,% ]*)*$/i,
  oldPath = /^(?![^]*[a-z]{4})[-\d.,\s@#mlcxetrvnfsawqybhgi]{0,4000}$/,
  oldPlace =
    /^(?:[-\d.,\s@#$;]|topLeft|topRight|bottomLeft|bottomRight|center|width|height|left|right|top|bottom|xcenter|ycenter|none|linear|sigma|any|auto|square|rectangle|rounded|oval|cloud|line|custom){0,400}$/,
  oldFormula =
    /^(?:val|sum|prod|mid|abs|min|max|if|mod|atan2|sin|cos|cosatan2|sinatan2|sqrt|sumangle|ellipse|tan)(?:\s+[-@#]?\w+){1,3}$/
const oldColour =
    /^(?:#[0-9a-f]{3,6}|black|silver|gr[ae]y|white|maroon|red|purple|fuchsia|green|lime|olive|yellow|navy|blue|teal|aqua|orange|none|auto|fill|this|window|windowText|windowFrame|menu|menuText|buttonFace|buttonShadow|buttonText|highlight|highlightText|infoBackground|infoText|scrollbar|background|3dLight|threeDShadow|threeDFace|threeDHighlight)(?:\s*\[\d+\])?(?:\s(?:darken|lighten|shade|tint|alpha)\(\d{1,3}\))?$/i,
  dashes = /^(?:(?:short|long)?(?:dash|dot)+|solid|[\d ]+)$/
const placed =
  /^\s*(?:-?[\d.]+(?:pt|in|cm|mm|px|pc|em|%|f|fd)?|absolute|relative|static|hidden|visible|inherit|auto|left|right|cent(?:er|red)|top|middle|bottom|inside|outside|margin|page|text|char|column|line|paragraph|(?:inner|outer|left|right|top|bottom)-margin-area|square|none|through|tight|t|f|true|false|vertical|horizontal|vertical-ideographic|bottom-to-top|top-to-bottom|(?:top|middle|bottom)(?:-center)?(?:-baseline)?|x|y|xy|normal|bold|italic)\s*$/i
const looks: ReadonlySet<string> = new Set([
  'position',
  'left',
  'top',
  'width',
  'height',
  'margin-left',
  'margin-top',
  'margin-right',
  'margin-bottom',
  'z-index',
  'rotation',
  'flip',
  'visibility',
  'mso-position-horizontal',
  'mso-position-horizontal-relative',
  'mso-position-vertical',
  'mso-position-vertical-relative',
  'mso-wrap-style',
  'mso-wrap-edited',
  'mso-wrap-distance-left',
  'mso-wrap-distance-right',
  'mso-wrap-distance-top',
  'mso-wrap-distance-bottom',
  'mso-width-percent',
  'mso-height-percent',
  'mso-width-relative',
  'mso-height-relative',
  'mso-fit-shape-to-text',
  'mso-layout-flow-alt',
  'layout-flow',
  'v-text-anchor',
  'text-align',
  'mso-left-percent',
  'mso-top-percent',
  'font-size',
  'font-weight',
  'font-style',
  'v-text-kern',
  'v-text-spacing',
  'v-same-letter-heights',
])
const oldStyle = (said: string): string =>
  said
    .split(';')
    .filter((s) => {
      const [name = '', value = ''] = s.split(':')
      return looks.has(name.trim().toLowerCase()) && placed.test(value)
    })
    .join(';')
const standardStyle =
  /^(?:Normal|Normal \(Web\)|Normal Table|Normal Indent|No List|No Spacing|Default Paragraph Font|Placeholder Text|heading [1-9]|index [1-9]|index heading|toc [1-9]|TOC Heading|Title|Subtitle|Strong|Emphasis|Quote|Intense Quote|(?:Subtle|Intense) (?:Emphasis|Reference)|Book Title|Bibliography|List Paragraph|List(?: (?:Bullet|Number|Continue))?(?: [2-5])?|caption|header|footer|page number|line number|(?:footnote|endnote|annotation) (?:text|reference|subject)|table of (?:figures|authorities)|toa heading|macro|envelope (?:address|return)|Closing|Signature|E-mail Signature|Body Text(?: (?:First )?Indent)?(?: [23])?|Message Header|Salutation|Date|Note Heading|Block Text|Hyperlink|FollowedHyperlink|Smart Hyperlink|Smart Link|Hashtag|Mention|Unresolved Mention|Document Map|Plain Text|HTML (?:Top|Bottom) of Form|HTML (?:Acronym|Address|Cite|Code|Definition|Keyboard|Preformatted|Sample|Typewriter|Variable)|Outline List [1-3]|Balloon Text|Revision|Table Grid(?: Light| [1-8])?|Table (?:Simple|Classic|Colorful|Columns|List|3D effects|Contemporary|Elegant|Professional|Subtle|Web|Theme)(?: [1-8])?|Plain Table [1-5]|(?:Light|Medium|Dark|Colorful) (?:Shading|List|Grid)(?: [1-3])?(?: Accent [1-6])?|(?:Grid|List) Table [1-7](?: (?:Light|Dark|Colorful))?(?: Accent [1-6])?)$/
export const isStandardStyle = (name: string): boolean => standardStyle.test(name.trim())
const documentDecisions: Readonly<NameDecisions> = {
  copied:
    'w:abstractNum w:abstractNumId w:active w:adjustLineHeightInTable w:adjustRightInd w:alignBordersAndEdges w:alignTablesRowByRow w:allowSpaceOfSameStyleInTable w:applyBreakingRules w:autoFormatOverride w:autoHyphenation w:autoRedefine w:autoSpaceDE w:autoSpaceDN w:autoSpaceLikeWord95 w:autofitToFirstFixedWidthCell w:b w:bCs ' +
    'w:background w:balanceSingleByteDoubleByteWidth w:bar w:basedOn w:bdo w:bdr w:between w:bibliography w:bidi w:bidiVisual w:body w:bookFoldPrinting w:bookFoldPrintingSheets w:bookFoldRevPrinting w:bookmarkEnd w:bookmarkStart w:bordersDoNotSurroundFooter w:bordersDoNotSurroundHeader w:bottom w:br w:cachedColBalance w:cantSplit ' +
    'w:caps w:characterSpacingControl w:checkBox w:checked w:citation w:clrSchemeMapping w:cnfStyle w:col w:color w:cols w:comboBox w:compat w:compatSetting w:consecutiveHyphenLimit w:contextualSpacing w:continuationSeparator w:convMailMergeEsc w:cr w:cs w:date w:dayLong w:dayShort w:ddList w:decimalSymbol w:default w:defaultTabStop ' +
    'w:dir w:dirty w:displayBackgroundShape w:displayHangulFixedWidth w:displayHorizontalDrawingGridEvery w:displayVerticalDrawingGridEvery w:doNotAutofitConstrainedTables w:doNotBreakConstrainedForcedTable w:doNotBreakWrappedTables w:doNotExpandShiftReturn w:doNotHyphenateCaps w:doNotLeaveBackslashAlone w:doNotSnapToGridInCell ' +
    'w:doNotSuppressIndentation w:doNotSuppressParagraphBorders w:doNotUseEastAsianBreakRules w:doNotUseHTMLParagraphAutoSpacing w:doNotUseIndentAsNumberingTabStop w:doNotVertAlignCellWithSp w:doNotVertAlignInTxbx w:doNotWrapTextWithPunct w:docDefaults w:docGrid w:docPartGallery w:docPartObj w:docPartUnique w:document w:drawing ' +
    'w:drawingGridHorizontalOrigin w:drawingGridHorizontalSpacing w:drawingGridVerticalOrigin w:drawingGridVerticalSpacing w:dropDownList w:dstrike w:eastAsianLayout w:effect w:em w:emboss w:enabled w:end w:endnote w:endnotePr w:endnoteRef w:endnoteReference w:endnotes w:equation w:evenAndOddHeaders w:ffData w:fitText w:flatBorders ' +
    'w:fldChar w:fldSimple w:footerReference w:footnote w:footnoteLayoutLikeWW8 w:footnotePr w:footnoteRef w:footnoteReference w:footnotes w:forgetLastTabAlignment w:formProt w:framePr w:ftr w:gallery w:gridAfter w:gridBefore w:gridCol w:gridSpan w:group w:growAutofit w:gutterAtTop w:hMerge w:hdr w:headerReference w:hidden w:hideMark ' +
    'w:highlight w:hps w:hpsBaseText w:hpsRaise w:hyperlink w:hyphenationZone w:i w:iCs w:id w:ilvl w:imprint w:ind w:insideH w:insideV w:instrText w:isLgl w:jc w:keepLines w:keepNext w:kern w:kinsoku w:lang w:latentStyles w:layoutRawTableWidth w:layoutTableRowsApart w:left w:lineWrapLikeWord6 w:link w:listEntry w:listSeparator ' +
    'w:lnNumType w:lock w:lsdException w:lvl w:lvlJc w:lvlOverride w:lvlPicBulletId w:lvlRestart w:lvlText w:mirrorIndents w:mirrorMargins w:monthLong w:monthShort w:multiLevelType w:mwSmallCaps w:name w:next w:noBorder w:noBreakHyphen w:noColumnBalance w:noExtraLineSpacing w:noLeading w:noLineBreaksAfter w:noLineBreaksBefore ' +
    'w:noProof w:noPunctuationKerning w:noSpaceRaiseLower w:noTabHangInd w:noWrap w:nsid w:num w:numFmt w:numId w:numIdMacAtCleanup w:numPicBullet w:numPr w:numRestart w:numStart w:numStyleLink w:numbering w:oMath w:outline w:outlineLvl w:overflowPunct w:p w:pBdr w:pPr w:pPrDefault w:pStyle w:pageBreakBefore w:paperSrc w:pgBorders ' +
    'w:pgMar w:pgNum w:pgNumType w:pgSz w:pict w:picture w:pos w:position w:printBodyTextBeforeHeader w:printColBlack w:printFractionalCharacterWidth w:printPostScriptOverText w:printTwoOnOne w:ptab w:qFormat w:r w:rFonts w:rPr w:rPrDefault w:rStyle w:result w:richText w:right w:rt w:rtl w:rtlGutter w:ruby w:rubyAlign w:rubyBase ' +
    'w:rubyPr w:sdt w:sdtContent w:sdtEndPr w:sdtPr w:sectPr w:selectFldWithFirstOrLastChar w:semiHidden w:separator w:settings w:shadow w:shapeLayoutLikeWW8 w:shd w:showBreaksInFrames w:showingPlcHdr w:smallCaps w:snapToGrid w:softHyphen w:spaceForUL w:spacing w:spacingInWholePoints w:specVanish w:splitPgBreakAndParaMark w:start ' +
    'w:startOverride w:strictFirstAndLastChars w:strike w:style w:styleLink w:stylePaneFormatFilter w:styles w:subFontBySize w:suff w:suppressAutoHyphens w:suppressBottomSpacing w:suppressLineNumbers w:suppressOverlap w:suppressSpBfAfterPgBrk w:suppressSpacingAtTopOfPage w:suppressTopSpacing w:suppressTopSpacingWP ' +
    'w:swapBordersFacingPages w:sym w:sz w:szCs w:t w:tab w:tabs w:tag w:tbl w:tblBorders w:tblCaption w:tblCellMar w:tblCellSpacing w:tblDescription w:tblGrid w:tblHeader w:tblInd w:tblLayout w:tblLook w:tblOverlap w:tblPr w:tblPrEx w:tblStyle w:tblStyleColBandSize w:tblStylePr w:tblStyleRowBandSize w:tblW w:tblpPr w:tc w:tcBorders ' +
    'w:tcFitText w:tcMar w:tcPr w:tcW w:temporary w:text w:textAlignment w:textDirection w:textboxTightWrap w:themeFontLang w:titlePg w:tl2br w:tmpl w:top w:topLinePunct w:tr w:tr2bl w:trHeight w:trPr w:trackRevisions w:truncateFontHeightsLikeWP6 w:txbxContent w:type w:u w:uiCompat97To2003 w:uiPriority w:ulTrailSpace w:underlineTabInNumList ' +
    'w:unhideWhenUsed w:useAltKinsokuLineBreakRules w:useAnsiKerningPairs w:useFELayout w:useNormalStyleForList w:usePrinterMetrics w:useSingleBorderforContiguousCells w:useWord2002TableStyleRules w:useWord97LineBreakRules w:vAlign w:vMerge w:vanish w:vertAlign w:view w:w w:wAfter w:wBefore w:webHidden w:widowControl w:wordWrap ' +
    'w:wpJustification w:wpSpaceWidth w:wrapTrailSpaces w:yearLong w:yearShort w:zoom m:acc m:accPr m:aln m:alnScr m:argPr m:argSz m:bar m:barPr m:baseJc m:begChr m:borderBox m:borderBoxPr m:box m:boxPr m:brk m:brkBin m:brkBinSub m:cGp m:cGpRule m:cSp m:chr m:count m:ctrlPr m:d m:dPr m:defJc m:deg m:degHide m:den m:diff m:dispDef m:e ' +
    'm:endChr m:eqArr m:eqArrPr m:f m:fName m:fPr m:func m:funcPr m:groupChr m:groupChrPr m:grow m:hideBot m:hideLeft m:hideRight m:hideTop m:intLim m:interSp m:intraSp m:jc m:lMargin m:lim m:limLoc m:limLow m:limLowPr m:limUpp m:limUppPr m:lit m:m m:mPr m:mathFont m:mathPr m:maxDist m:mc m:mcJc m:mcPr m:mcs m:mr m:nary m:naryLim ' +
    'm:naryPr m:noBreak m:nor m:num m:oMath m:oMathPara m:oMathParaPr m:objDist m:opEmu m:phant m:phantPr m:plcHide m:pos m:postSp m:preSp m:r m:rMargin m:rPr m:rSp m:rSpRule m:rad m:radPr m:sPre m:sPrePr m:sSub m:sSubPr m:sSubSup m:sSubSupPr m:sSup m:sSupPr m:scr m:sepChr m:show m:shp m:smallFrac m:strikeBLTR m:strikeH m:strikeTLBR ' +
    'm:strikeV m:sty m:sub m:subHide m:sup m:supHide m:t m:transp m:type m:vertJc m:wrapIndent m:wrapRight m:zeroAsc m:zeroDesc m:zeroWid wp:align wp:anchor wp:cNvGraphicFramePr wp:docPr wp:effectExtent wp:extent wp:inline wp:lineTo wp:posOffset wp:positionH wp:positionV wp:simplePos wp:start wp:wrapNone wp:wrapPolygon wp:wrapSquare ' +
    'wp:wrapThrough wp:wrapTight wp:wrapTopAndBottom wp14:pctHeight wp14:pctPosHOffset wp14:pctPosVOffset wp14:pctWidth wp14:sizeRelH wp14:sizeRelV wps:bodyPr wps:cNvCnPr wps:cNvPr wps:cNvSpPr wps:linkedTxbx wps:spPr wps:style wps:txbx wps:wsp wpg:cNvFrPr wpg:cNvGrpSpPr wpg:cNvPr wpg:graphicFrame wpg:grpSp wpg:grpSpPr wpg:wgp wpg:xfrm ' +
    'wpc:bg wpc:graphicFrame wpc:whole wpc:wpc w14:alpha w14:bevel w14:bevelB w14:bevelT w14:camera w14:checkbox w14:checked w14:checkedState w14:cntxtAlts w14:contourClr w14:extrusionClr w14:fillToRect w14:glow w14:gradFill w14:gs w14:gsLst w14:hueMod w14:ligatures w14:lightRig w14:lin w14:lum w14:lumMod w14:lumOff w14:miter ' +
    'w14:noFill w14:numForm w14:numSpacing w14:path w14:props3d w14:prstDash w14:reflection w14:rot w14:round w14:sat w14:satMod w14:satOff w14:scene3d w14:schemeClr w14:shade w14:shadow w14:solidFill w14:srgbClr w14:styleSet w14:stylisticSets w14:textFill w14:textOutline w14:tint w14:uncheckedState w15:collapsed w15:footnoteColumns ' +
    'w15:repeatingSection w15:repeatingSectionItem w16se:symEx v:arc v:background v:curve v:f v:fill v:formulas v:group v:h v:handles v:imagedata v:line v:oval v:path v:polyline v:rect v:roundrect v:shadow v:shape v:shapetype v:stroke v:textbox v:textpath o:bottom o:callout o:column o:extrusion o:fill o:left o:lock o:right o:skew ' +
    'o:top w10:anchorlock w10:borderbottom w10:borderleft w10:borderright w10:bordertop w10:wrap',
  leftOut:
    'w:activeRecord w:activeWritingStyle w:addressFieldName w:alias w:aliases w:allowPNG w:altChunk w:altChunkPr w:altName w:alwaysMergeEmptyNamespace w:alwaysShowPlaceholderText w:annotationRef w:attachedSchema w:attachedTemplate w:attr w:autoCaption w:autoCaptions w:behavior w:behaviors w:blockQuote w:bodyDiv w:calcOnExit w:calendar ' +
    'w:caption w:captions w:category w:cellDel w:cellIns w:cellMerge w:charset w:checkErrors w:clickAndTypeStyle w:colDelim w:column w:comment w:commentRangeEnd w:commentRangeStart w:commentReference w:comments w:connectString w:contentPart w:control w:customXml w:customXmlDelRangeEnd w:customXmlDelRangeStart w:customXmlInsRangeEnd ' +
    'w:customXmlInsRangeStart w:customXmlMoveFromRangeEnd w:customXmlMoveFromRangeStart w:customXmlMoveToRangeEnd w:customXmlMoveToRangeStart w:customXmlPr w:dataBinding w:dataSource w:dataType w:dateFormat w:defaultTableStyle w:del w:delInstrText w:delText w:description w:destination w:div w:divBdr w:divId w:divs w:divsChild ' +
    'w:doNotAutoCompressPictures w:doNotDemarcateInvalidXml w:doNotDisplayPageBoundaries w:doNotIncludeSubdocsInStats w:doNotOrganizeInFolder w:doNotRelyOnCSS w:doNotSaveAsSingleFile w:doNotShadeFormData w:doNotSuppressBlankLines w:doNotTrackFormatting w:doNotTrackMoves w:doNotUseLongFileNames w:doNotUseMarginsForDrawingGridOrigin ' +
    'w:doNotValidateAgainstSchema w:docPart w:docPartBody w:docPartCategory w:docPartList w:docPartPr w:docParts w:docVar w:docVars w:documentProtection w:documentType w:dynamicAddress w:embedBold w:embedBoldItalic w:embedItalic w:embedRegular w:embedSystemFonts w:embedTrueTypeFonts w:encoding w:entryMacro w:exitMacro w:fHdr w:family ' +
    'w:fieldMapData w:fldData w:font w:fonts w:forceUpgrade w:format w:formsDesign w:frame w:frameLayout w:frameset w:framesetSplitbar w:glossaryDocument w:guid w:hdrShapeDefaults w:headerSource w:helpText w:hideGrammaticalErrors w:hideSpellingErrors w:ignoreMixedContent w:ins w:lastRenderedPageBreak w:legacy w:lid w:linkStyles ' +
    'w:linkToQuery w:linkedToFile w:listItem w:locked w:mailAsAttachment w:mailMerge w:mailSubject w:mainDocumentType w:mappedName w:marBottom w:marH w:marLeft w:marRight w:marTop w:marW w:matchSrc w:maxLength w:moveFrom w:moveFromRangeEnd w:moveFromRangeStart w:moveTo w:moveToRangeEnd w:moveToRangeStart w:movie w:noEndnote ' +
    'w:noResizeAllowed w:notTrueType w:numberingChange w:object w:objectEmbed w:objectLink w:odso w:optimizeForBrowser w:pPrChange w:panose1 w:permEnd w:permStart w:personal w:personalCompose w:personalReply w:pitch w:pixelsPerInch w:placeholder w:printFormsData w:printerSettings w:proofErr w:proofState w:query w:rPrChange ' +
    'w:readModeInkLockDown w:recipientData w:recipients w:relyOnVML w:removeDateAndTime w:removePersonalInformation w:revisionView w:rsid w:rsidRoot w:rsids w:saveFormsData w:saveInvalidXml w:savePreviewPicture w:saveSubsetFonts w:saveThroughXslt w:saveXmlDataOnly w:scrollbar w:sectPrChange w:shapeDefaults w:showEnvelope w:showXMLTags ' +
    'w:sig w:size w:sizeAuto w:sourceFileName w:src w:statusText w:storeMappedDataAs w:styleLockQFSet w:styleLockTheme w:stylePaneSortMethod w:subDoc w:summaryLength w:table w:targetScreenSz w:tblGridChange w:tblPrChange w:tblPrExChange w:tcPrChange w:textInput w:trPrChange w:types w:udl w:uniqueTag w:updateFields ' +
    'w:useXSLTWhenSaving w:viewMergedData w:webSettings w:writeProtection wps:extLst wpg:extLst wpc:extLst w14:cNvContentPartPr w14:cNvPr w14:conflictDel w14:conflictIns w14:conflictMode w14:contentPart w14:customXmlConflictDelRangeEnd w14:customXmlConflictDelRangeStart w14:customXmlConflictInsRangeEnd ' +
    'w14:customXmlConflictInsRangeStart w14:defaultImageDpi w14:discardImageEditingData w14:docId w14:entityPicker w14:extLst w14:nvContentPartPr w14:xfrm w15:appearance w15:chartTrackingRefBased w15:color w15:commentEx w15:commentsEx w15:dataBinding w15:doNotAllowInsertDeleteSection w15:docId w15:people w15:person w15:presenceInfo ' +
    'w15:sectionTitle w15:webExtensionCreated w15:webExtensionLinked w16cex:commentExtensible w16cex:commentsExtensible w16cex:extLst w16cid:commentId w16cid:commentsIds w16cur:ext v:image o:FieldCodes o:LinkType o:LockedField o:OLEObject o:clippath o:colormenu o:colormru o:complex o:diagram o:entry o:idmap o:ink o:proxy o:r ' +
    'o:regrouptable o:rel o:relationtable o:rules o:shapedefaults o:shapelayout o:signatureline',
  texts: {
    'wp:docPr/id': drawingNumber,
    'pic:cNvPr/id': drawingNumber,
    'w:rsidR': 'left out',
    'w:rsidRPr': 'left out',
    'w:rsidDel': 'left out',
    'w:rsidP': 'left out',
    'w:rsidRDefault': 'left out',
    'w:rsidTr': 'left out',
    'w:rsidSect': 'left out',
    'w14:noSpellErr': 'left out',
    'w:fullDate': 'left out',
    'wp14:editId': 'left out',
    'wp14:anchorId': 'left out',
    'w:lastValue': 'left out',
    'w:docLocation': 'left out',
    'w:tgtFrame': 'left out',
    'w:tooltip': 'left out',
    'w:anchor': idLike,
    'w:color': colour,
    'w:fill': colour,
    'w:t/#': 'as it stands',
    'm:t/#': 'as it stands',
    'w:instrText/#': 'as it stands',
    'w:instr': 'as it stands',
    'w:listEntry/w:val': 'as it stands',
    'w:lvlText/w:val': 'as it stands',
    'w:name/w:val': styleId,
    'w:basedOn/w:val': styleId,
    'w:next/w:val': styleId,
    'w:link/w:val': styleId,
    'w:pStyle/w:val': styleId,
    'w:rStyle/w:val': styleId,
    'w:tblStyle/w:val': styleId,
    'w:styleLink/w:val': styleId,
    'w:numStyleLink/w:val': styleId,
    'w:style/w:styleId': styleId,
    'w:style/w:val': styleId,
    'w:bookmarkStart/w:name': idLike,
    'w:id': number,
    'w:abstractNumId': number,
    'w:numId': number,
    'w:abstractNumId/w:val': number,
    'w:numId/w:val': number,
    'w:tag/w:val': /^office:l_\w+$/,
    'w:docPartGallery/w:val':
      /^(?:Table of Contents|Page Numbers \((?:Top|Bottom) of Page\)|Page Numbers \(Margins\)|Cover Pages|Bibliographies|Watermarks|Headers|Footers)$/,
    'w:lsdException/w:name': standardStyle,
    'w:tblCaption/w:val': textForAll,
    'w:tblDescription/w:val': textForAll,
    'w:compatSetting/w:uri': /^https?:\/\/schemas\.microsoft\.com\/office\/word$/,
    'w:compatSetting/w:val': /^\d{1,3}$/,
    'w:decimalSymbol/w:val': oneSign,
    'w:listSeparator/w:val': oneSign,
    'w:default/w:val': /^(?:\d{1,3}|true|false|on|off)$/,
    'w:noLineBreaksAfter/w:val': /^[^\p{L}\p{N}]{0,200}$/u,
    'w:noLineBreaksBefore/w:val': /^[^\p{L}\p{N}]{0,200}$/u,
    'w:lang': language,
    'w:lang/w:val': language,
    'w:lang/w:bidi': language,
    'w:lang/w:eastAsia': language,
    'w:themeFontLang/w:val': language,
    'w:themeFontLang/w:bidi': language,
    'w:themeFontLang/w:eastAsia': language,
    'w:ascii': font,
    'w:hAnsi': font,
    'w:cs': font,
    'w:eastAsia': font,
    'w:sym/w:font': font,
    'w14:font': font,
    'w16se:font': font,
    'm:mathFont/m:val': font,
    'w:sz/w:val': measure,
    'w:color/w:val': colour,
    'w:numFmt/w:format': /^[\p{N}, .]{0,40}$/u,
    'm:begChr/m:val': oneSign,
    'm:chr/m:val': oneSign,
    'm:endChr/m:val': oneSign,
    'm:sepChr/m:val': oneSign,
    'wp:align/#': /^(?:left|right|center|inside|outside|top|bottom)$/,
    'wp:posOffset/#': /^-?\d+$/,
    'wp14:pctHeight/#': /^-?\d+$/,
    'wp14:pctWidth/#': /^-?\d+$/,
    'wp14:pctPosHOffset/#': /^-?\d+$/,
    'wp14:pctPosVOffset/#': /^-?\d+$/,
    uri: 'left out',
    'r:id': relation,
    'o:relid': relation,
    'r:pict': relation,
    'r:href': 'left out',
    src: 'left out',
    href: 'left out',
    target: 'left out',
    'o:href': 'left out',
    'o:althref': 'left out',
    'o:title': 'left out',
    class: 'left out',
    'o:gfxdata': 'left out',
    equationxml: 'left out',
    'o:tableproperties': 'left out',
    'o:tablelimits': 'left out',
    'o:master': 'left out',
    'o:spid': /^_x0000_[a-z]{1,2}\d{1,9}$/,
    id: /^(?:\d{1,10}|_x0000_[a-z]{1,2}\d{1,9}|\{?[0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}\}?)$/,
    alt: textForAll,
    style: oldStyle,
    'v:shape/type': /^#_x0000_[a-z]{1,2}\d{1,9}$/,
    'o:callout/type': oldPlace,
    'v:textpath/string': 'as it stands',
    'v:shape/path': oldPath,
    'v:shapetype/path': oldPath,
    'v:path/v': oldPath,
    'v:f/eqn': oldFormula,
    coordsize: oldNumbers,
    coordorigin: oldNumbers,
    wrapcoords: oldNumbers,
    adj: oldNumbers,
    points: oldNumbers,
    strokeweight: oldNumbers,
    opacity: oldNumbers,
    'o:opacity2': oldNumbers,
    size: oldNumbers,
    origin: oldNumbers,
    inset: oldNumbers,
    offset: oldNumbers,
    offset2: oldNumbers,
    arcsize: oldNumbers,
    from: oldNumbers,
    to: oldNumbers,
    control1: oldNumbers,
    control2: oldNumbers,
    matrix: oldNumbers,
    weight: oldNumbers,
    miterlimit: oldNumbers,
    imagesize: oldNumbers,
    focus: oldNumbers,
    focussize: oldNumbers,
    focusposition: oldNumbers,
    cropleft: oldNumbers,
    croptop: oldNumbers,
    cropright: oldNumbers,
    cropbottom: oldNumbers,
    gain: oldNumbers,
    blacklevel: oldNumbers,
    gamma: oldNumbers,
    limo: oldNumbers,
    textboxrect: oldPath,
    'o:connectlocs': oldPath,
    'o:connectangles': oldNumbers,
    position: oldPlace,
    polar: oldPlace,
    map: oldPlace,
    xrange: oldPlace,
    yrange: oldPlace,
    radiusrange: oldPlace,
    fillcolor: oldColour,
    strokecolor: oldColour,
    color: oldColour,
    color2: oldColour,
    chromakey: oldColour,
    embosscolor: oldColour,
    recolortarget: oldColour,
    'o:bordertopcolor': oldColour,
    'o:borderleftcolor': oldColour,
    'o:borderbottomcolor': oldColour,
    'o:borderrightcolor': oldColour,
    dashstyle: dashes,
    method: oldPlace,
    colors: (said) =>
      said.split(';').every((x) => /^\s*-?[\d.]+[%f]?\s+\S/.test(x) && oldColour.test(x.trim().replace(/^\S+\s+/, '')))
        ? said
        : undefined,
    gap: oldNumbers,
    drop: oldPlace,
    distance: oldNumbers,
    length: oldNumbers,
    viewpointorigin: oldNumbers,
    viewpoint: oldNumbers,
    skewamt: oldNumbers,
    foredepth: oldNumbers,
    backdepth: oldNumbers,
    orientation: oldNumbers,
    rotationcenter: oldNumbers,
    rotationangle: oldNumbers,
    specularity: oldNumbers,
    diffusity: oldNumbers,
    edge: oldNumbers,
    facet: oldNumbers,
    brightness: oldNumbers,
    lightposition: oldNumbers,
    lightlevel: oldNumbers,
    lightposition2: oldNumbers,
    lightlevel2: oldNumbers,
  },
}
export const documentPrefixes = [
  'w',
  'm',
  'wp',
  'wp14',
  'wps',
  'wpg',
  'wpc',
  'w14',
  'w15',
  'w16cex',
  'w16cid',
  'w16cur',
  'w16se',
  'v',
  'o',
  'w10',
  'a',
  'pic',
  'a14',
  'a15',
  'a16',
  'asvg',
  'adec',
  'a1611',
  'ahyp',
  'thm15',
  'c',
  'cdr',
  'c14',
  'c15',
  'c16',
  'c16r3',
  'cs',
  'cx',
  'dgm',
  'dsp',
] as const
export const allowedInDocuments = (): AllowedNames =>
  new AllowedNames([
    documentDecisions,
    chartDecisions,
    chartStyleDecisions,
    newChartDecisions,
    diagramDecisions,
    drawingDecisions,
  ])
