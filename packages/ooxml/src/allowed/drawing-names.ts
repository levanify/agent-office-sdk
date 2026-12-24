import type { NameDecisions } from './allowed-names.ts'
import { nameForAll, textForAll } from './names-for-all.ts'

const idLike = /^[-\w.:{}+]{1,64}$/,
  language = /^(?:x-none|[a-z]{2,3}(?:-[a-z]{4})?(?:-(?:[a-z]{2}|\d{3}))?(?:-valencia|_tradnl|-tarask)?)$/i,
  guide = /^[-\w+*/?: .]{0,400}$/,
  font = /^[^\n]{0,64}$/,
  place = /^\d+$/
const cellsOnly = (said: string): string => {
  const cells = /^[^]*!(\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)$/.exec(said)?.[1]
  return `Sheet1!${cells ?? '$A$1'}`
}
export const drawingDecisions: Readonly<NameDecisions> = {
  copied:
    'a:accent1 a:accent2 a:accent3 a:accent4 a:accent5 a:accent6 a:ahLst a:ahPolar a:ahXY a:alpha a:alphaBiLevel a:alphaCeiling a:alphaFloor a:alphaInv a:alphaMod a:alphaModFix a:alphaOff a:alphaOutset a:alphaRepl a:anchor a:arcTo a:avLst a:backdrop a:band1H a:band1V a:band2H a:band2V a:bevel a:bevelB a:bevelT a:bgClr a:bgFillStyleLst ' +
    'a:biLevel a:blend a:blip a:blipFill a:blue a:blueMod a:blueOff a:blur a:bodyPr a:bottom a:br a:buAutoNum a:buBlip a:buChar a:buClr a:buClrTx a:buFont a:buFontTx a:buNone a:buSzPct a:buSzPts a:buSzTx a:cNvCxnSpPr a:cNvGraphicFramePr a:cNvGrpSpPr a:cNvPicPr a:cNvPr a:cNvSpPr a:camera a:cell3D a:chExt a:chOff a:chart a:clrChange ' +
    'a:clrFrom a:clrMap a:clrRepl a:clrScheme a:clrTo a:close a:comp a:cont a:contourClr a:cs a:cubicBezTo a:custDash a:custGeom a:cxn a:cxnLst a:cxnSp a:cxnSpLocks a:defPPr a:defRPr a:dgm a:dk1 a:dk2 a:ds a:duotone a:ea a:effect a:effectDag a:effectLst a:effectRef a:effectStyle a:effectStyleLst a:endCxn a:endParaRPr a:ext a:extrusionClr ' +
    'a:fgClr a:fill a:fillOverlay a:fillRect a:fillRef a:fillStyleLst a:fillToRect a:firstCol a:firstRow a:flatTx a:fld a:fmtScheme a:folHlink a:font a:fontRef a:fontScheme a:gamma a:gd a:gdLst a:glow a:gradFill a:graphic a:graphicData a:graphicFrame a:graphicFrameLocks a:gray a:grayscl a:green a:greenMod a:greenOff a:gridCol ' +
    'a:grpFill a:grpSp a:grpSpLocks a:grpSpPr a:gs a:gsLst a:headEnd a:highlight a:hlink a:hlinkClick a:hsl a:hslClr a:hue a:hueMod a:hueOff a:innerShdw a:insideH a:insideV a:inv a:invGamma a:lastCol a:lastRow a:latin a:left a:lightRig a:lin a:ln a:lnB a:lnBlToTr a:lnDef a:lnL a:lnR a:lnRef a:lnSpc a:lnStyleLst a:lnT a:lnTlToBr a:lnTo ' +
    'a:lstStyle a:lt1 a:lt2 a:lum a:lumMod a:lumOff a:lvl1pPr a:lvl2pPr a:lvl3pPr a:lvl4pPr a:lvl5pPr a:lvl6pPr a:lvl7pPr a:lvl8pPr a:lvl9pPr a:majorFont a:masterClrMapping a:minorFont a:miter a:moveTo a:neCell a:noAutofit a:noFill a:norm a:normAutofit a:nvCxnSpPr a:nvGraphicFramePr a:nvGrpSpPr a:nvPicPr a:nvSpPr a:nwCell ' +
    'a:objectDefaults a:off a:outerShdw a:overrideClrMapping a:p a:pPr a:path a:pathLst a:pattFill a:pic a:picLocks a:pos a:prstClr a:prstDash a:prstGeom a:prstShdw a:prstTxWarp a:pt a:quadBezTo a:r a:rPr a:rect a:red a:redMod a:redOff a:reflection a:relOff a:right a:rot a:round a:rtl a:sat a:satMod a:satOff a:scene3d a:schemeClr ' +
    'a:scrgbClr a:seCell a:shade a:softEdge a:solidFill a:sp a:sp3d a:spAutoFit a:spDef a:spLocks a:spPr a:spcAft a:spcBef a:spcPct a:spcPts a:srcRect a:srgbClr a:stCxn a:stretch a:style a:swCell a:sx a:sy a:sym a:sysClr a:t a:tab a:tabLst a:tableStyle a:tableStyleId a:tailEnd a:tbl a:tblBg a:tblGrid a:tblPr a:tblStyle a:tblStyleLst ' +
    'a:tc a:tcBdr a:tcPr a:tcStyle a:tcTxStyle a:theme a:themeElements a:themeManager a:themeOverride a:tile a:tileRect a:tint a:tl2br a:top a:tr a:tr2bl a:txBody a:txDef a:txSp a:uFill a:uFillTx a:uLn a:uLnTx a:up a:useSpRect a:wholeTbl a:xfrm pic:blipFill pic:cNvPicPr pic:cNvPr pic:nvPicPr pic:pic pic:spPr a14:m a16:colId a16:rowId ' +
    'adec:decorative',
  leftOut:
    'a:audioCd a:audioFile a:bldChart a:bldDgm a:custClr a:custClrLst a:end a:extLst a:extraClrScheme a:extraClrSchemeLst a:hlinkHover a:hlinkMouseOver a:quickTimeFile a:snd a:st a:videoFile a:wavAudioFile a14:artisticBlur a14:artisticCement a14:artisticChalkSketch a14:artisticCrisscrossEtching a14:artisticCutout ' +
    'a14:artisticFilmGrain a14:artisticGlass a14:artisticGlowDiffused a14:artisticGlowEdges a14:artisticLightScreen a14:artisticLineDrawing a14:artisticMarker a14:artisticMosiaicBubbles a14:artisticPaintBrush a14:artisticPaintStrokes a14:artisticPastelsSmooth a14:artisticPencilGrayscale a14:artisticPencilSketch a14:artisticPhotocopy ' +
    'a14:artisticPlasticWrap a14:artisticTexturizer a14:artisticWatercolorSponge a14:backgroundMark a14:backgroundRemoval a14:brightnessContrast a14:cNvContentPartPr a14:cNvPr a14:cameraTool a14:colorTemperature a14:compatExt a14:contentPart a14:cpLocks a14:extLst a14:foregroundMark a14:hiddenEffects a14:hiddenFill a14:hiddenLine ' +
    'a14:hiddenScene3d a14:hiddenSp3d a14:imgEffect a14:imgLayer a14:imgProps a14:isCanvas a14:nvContentPartPr a14:saturation a14:shadowObscured a14:sharpenSoften a14:useLocalDpi a14:xfrm a15:backgroundPr a15:nonVisualGroupProps a15:objectPr a15:signatureLine a16:creationId a16:cxnDERefs a16:predDERef asvg:svgBlip a1611:picAttrSrcUrl ' +
    'ahyp:hlinkClr thm15:extLst thm15:themeFamily thm15:themeVariant thm15:themeVariantLst',
  texts: {
    name: nameForAll,
    descr: textForAll,
    title: textForAll,
    'r:embed': idLike,
    'r:id': idLike,
    'r:link': 'left out',
    typeface: font,
    'a:font/script': idLike,
    'a:buChar/char': /^.{1,8}$/su,
    'a:t/#': 'as it stands',
    lang: language,
    altLang: language,
    bmk: 'left out',
    uri: 'left out',
    'a:graphicData/uri':
      /^https?:\/\/(?:schemas\.(?:openxmlformats\.org|microsoft\.com)|purl\.oclc\.org\/ooxml)\/[\w./-]+$/,
    'a:fld/type': idLike,
    'a:tableStyleId/#': idLike,
    styleName: () => 'Table style',
    'a:theme/name': () => 'Theme',
    'a:clrScheme/name': () => 'Colours',
    'a:fontScheme/name': () => 'Fonts',
    'a:fmtScheme/name': () => 'Looks',
    'a:cont/name': idLike,
    'a:effectDag/name': idLike,
    'a:effect/ref': idLike,
    'a:gd/name': idLike,
    fmla: guide,
    gdRefR: idLike,
    minR: idLike,
    maxR: idLike,
    gdRefAng: idLike,
    minAng: idLike,
    maxAng: idLike,
    gdRefX: idLike,
    minX: idLike,
    maxX: idLike,
    gdRefY: idLike,
    minY: idLike,
    maxY: idLike,
    wR: idLike,
    hR: idLike,
    stAng: idLike,
    swAng: idLike,
    ang: idLike,
    x: idLike,
    y: idLike,
    'a:rect/l': idLike,
    'a:rect/t': idLike,
    'a:rect/r': idLike,
    'a:rect/b': idLike,
    tooltip: 'as it stands',
    invalidUrl: 'left out',
    tgtFrame: 'left out',
    action: /^ppaction:\/\/(?:hlinkshowjump\?jump=\w+|hlinksldjump)$/,
  },
}
export const chartDecisions: Readonly<NameDecisions> = {
  copied:
    'c:applyToEnd c:applyToFront c:applyToSides c:area3DChart c:areaChart c:auto c:autoTitleDeleted c:axId c:axPos c:backWall c:backward c:bandFmt c:bandFmts c:bar3DChart c:barChart c:barDir c:baseTimeUnit c:bubble3D c:bubbleChart c:bubbleScale c:bubbleSize c:builtInUnit c:cat c:catAx c:chart c:chartSpace c:clrMapOvr c:crossAx ' +
    'c:crossBetween c:crosses c:crossesAt c:custSplit c:custUnit c:dLbl c:dLblPos c:dLbls c:dPt c:dTable c:date1904 c:dateAx c:delete c:depthPercent c:dispBlanksAs c:dispEq c:dispRSqr c:dispUnits c:dispUnitsLbl c:doughnutChart c:downBars c:dropLines c:errBarType c:errBars c:errDir c:errValType c:explosion c:ext c:extLst c:f ' +
    'c:firstSliceAng c:floor c:formatCode c:forward c:gapDepth c:gapWidth c:grouping c:h c:hMode c:hPercent c:hiLowLines c:holeSize c:idx c:intercept c:invertIfNegative c:lang c:layout c:layoutTarget c:lblAlgn c:lblOffset c:leaderLines c:legend c:legendEntry c:legendPos c:line3DChart c:lineChart c:logBase c:lvl c:majorGridlines ' +
    'c:majorTickMark c:majorTimeUnit c:majorUnit c:manualLayout c:marker c:max c:min c:minorGridlines c:minorTickMark c:minorTimeUnit c:minorUnit c:minus c:multiLvlStrCache c:multiLvlStrRef c:name c:noEndCap c:noMultiLvlLbl c:numCache c:numFmt c:numLit c:numRef c:ofPieChart c:ofPieType c:order c:orientation c:overlap c:overlay ' +
    'c:period c:perspective c:pictureFormat c:pictureOptions c:pictureStackUnit c:pie3DChart c:pieChart c:plotArea c:plotVisOnly c:plus c:pt c:ptCount c:rAngAx c:radarChart c:radarStyle c:rich c:rotX c:rotY c:roundedCorners c:scaling c:scatterChart c:scatterStyle c:secondPiePt c:secondPieSize c:separator c:ser c:serAx c:serLines ' +
    'c:shape c:showBubbleSize c:showCatName c:showDLblsOverMax c:showHorzBorder c:showKeys c:showLeaderLines c:showLegendKey c:showNegBubbles c:showOutline c:showPercent c:showSerName c:showVal c:showVertBorder c:sideWall c:size c:sizeRepresents c:smooth c:spPr c:splitPos c:splitType c:stockChart c:strCache c:strLit c:strRef c:style ' +
    'c:surface3DChart c:surfaceChart c:symbol c:thickness c:tickLblPos c:tickLblSkip c:tickMarkSkip c:title c:trendline c:trendlineLbl c:trendlineType c:tx c:txPr c:upBars c:upDownBars c:userShapes c:v c:val c:valAx c:varyColors c:view3D c:w c:wMode c:wireframe c:x c:xMode c:xVal c:y c:yMode c:yVal cdr:absSizeAnchor cdr:blipFill ' +
    'cdr:cNvCxnSpPr cdr:cNvGraphicFramePr cdr:cNvGrpSpPr cdr:cNvPicPr cdr:cNvPr cdr:cNvSpPr cdr:cxnSp cdr:ext cdr:from cdr:graphicFrame cdr:grpSp cdr:grpSpPr cdr:nvCxnSpPr cdr:nvGraphicFramePr cdr:nvGrpSpPr cdr:nvPicPr cdr:nvSpPr cdr:pic cdr:relSizeAnchor cdr:sp cdr:spPr cdr:style cdr:to cdr:txBody cdr:x cdr:xfrm cdr:y ' +
    'c14:invertSolidFillFmt c14:spPr c14:style c15:datalabelsRange c15:dlblRangeCache c15:f c15:layout c15:leaderLines c15:showDataLabelsRange c15:showLeaderLines c15:spPr c16r3:dataDisplayOptions16 c16r3:dispNaAsBlank',
  leftOut:
    'c:autoUpdate c:chartObject c:data c:evenFooter c:evenHeader c:externalData c:firstFooter c:firstHeader c:fmtId c:formatting c:headerFooter c:legacyDrawingHF c:oddFooter c:oddHeader c:pageMargins c:pageSetup c:pivotFmt c:pivotFmts c:pivotSource c:printSettings c:protection c:selection c:userInterface c14:dropZoneCategories ' +
    'c14:dropZoneData c14:dropZoneFilter c14:dropZoneSeries c14:dropZonesVisible c14:inSketchMode c14:pivotOptions c14:showSketchBtn c14:sketchOptions c15:autoCat c15:bubble3D c15:cat c15:categoryFilterException c15:categoryFilterExceptions c15:dLbl c15:dlblFTEntry c15:dlblFieldTable c15:dlblFieldTableCache c15:explosion ' +
    'c15:filteredAreaSeries c15:filteredBarSeries c15:filteredBubbleSeries c15:filteredCategoryTitle c15:filteredLineSeries c15:filteredPieSeries c15:filteredRadarSeries c15:filteredScatterSeries c15:filteredSeriesTitle c15:filteredSurfaceSeries c15:formulaRef c15:fullRef c15:invertIfNegative c15:levelRef c15:marker c15:numFmt ' +
    'c15:pivotSource c15:ser c15:sqref c15:tx c15:txfldGUID c15:xForSave c16:bubble3D c16:categoryFilterException c16:categoryFilterExceptions c16:dLbl c16:datapointuniqueidmap c16:explosion c16:filteredLitCache c16:invertIfNegative c16:literalDataChart c16:marker c16:multiLvlStrCache c16:numCache c16:pivotOptions16 c16:ptentry ' +
    'c16:ptidx c16:showExpandCollapseFieldButtons c16:spPr c16:strCache c16:uniqueID c16:uniqueId',
  texts: {
    'c:chartSpace/version': 'left out',
    featureList: 'left out',
    fallbackImg: 'left out',
    'c:ext/uri': idLike,
    'c:f/#': cellsOnly,
    'c15:f/#': cellsOnly,
    'c:formatCode/#': 'as it stands',
    formatCode: 'as it stands',
    'c:lang/val': language,
    'c:name/#': 'as it stands',
    'c:separator/#': /^.{0,8}$/su,
    'c:v/#': 'as it stands',
    macro: 'left out',
    textlink: 'left out',
    'cdr:x/#': /^-?[\d.]+$/,
    'cdr:y/#': /^-?[\d.]+$/,
  },
}
export const newChartDecisions: Readonly<NameDecisions> = {
  copied:
    'cx:aggregation cx:axis cx:axisId cx:binCount cx:binSize cx:binning cx:catScaling cx:chart cx:chartData cx:chartSpace cx:clrMapOvr cx:data cx:dataId cx:dataLabel cx:dataLabelHidden cx:dataLabels cx:dataPt cx:ext cx:extLst cx:extremeValue cx:f cx:fmtOvr cx:fmtOvrs cx:geography cx:idx cx:layoutPr cx:legend cx:lvl cx:majorGridlines cx:majorTickMarks ' +
    'cx:max cx:maxColor cx:mid cx:midColor cx:min cx:minColor cx:minorGridlines cx:minorTickMarks cx:numDim cx:numFmt cx:number cx:offset cx:parentLabelLayout cx:percent cx:plotArea cx:plotAreaRegion cx:plotSurface cx:pt cx:regionLabelLayout cx:rich cx:separator cx:series cx:spPr cx:statistics cx:strDim cx:subtotals cx:tickLabels ' +
    'cx:title cx:tx cx:txData cx:txPr cx:units cx:unitsLabel cx:v cx:valScaling cx:valueColorPositions cx:valueColors cx:visibility',
  leftOut:
    'cx:address cx:binary cx:clear cx:copyright cx:copyrights cx:entityType cx:evenFooter cx:evenHeader cx:externalData cx:firstFooter cx:firstHeader cx:geoCache cx:geoChildEntities cx:geoChildEntitiesQuery cx:geoChildEntitiesQueryResult cx:geoChildEntitiesQueryResults cx:geoChildTypes cx:geoData ' +
    'cx:geoDataEntityQuery cx:geoDataEntityQueryResult cx:geoDataEntityQueryResults cx:geoDataPointQuery cx:geoDataPointToEntityQuery cx:geoDataPointToEntityQueryResult cx:geoDataPointToEntityQueryResults cx:geoEntity cx:geoHierarchyEntity cx:geoLocation cx:geoLocationQuery cx:geoLocationQueryResult cx:geoLocationQueryResults ' +
    'cx:geoLocations cx:geoParentEntitiesQuery cx:geoParentEntitiesQueryResult cx:geoParentEntitiesQueryResults cx:geoParentEntity cx:geoPolygon cx:geoPolygons cx:headerFooter cx:nf cx:oddFooter cx:oddHeader cx:openxmlsdk_49BECFFA_3B03_4D13_8272_D6CCB22579E3 cx:pageMargins cx:pageSetup cx:printSettings',
  texts: {
    'cx:chartSpace/version': 'left out',
    featureList: 'left out',
    fallbackImg: 'left out',
    'cx:ext/uri': idLike,
    'cx:f/#': cellsOnly,
    'cx:axisId/#': place,
    'cx:binCount/#': place,
    'cx:binSize/#': /^[-\d.eE+]+$/,
    underflow: idLike,
    overflow: idLike,
    gapWidth: idLike,
    cultureLanguage: language,
    cultureRegion: idLike,
    attribution: 'left out',
    'cx:lvl/name': 'left out',
    formatCode: 'as it stands',
    'cx:pt/#': 'as it stands',
    'cx:separator/#': /^.{0,8}$/su,
    uniqueId: idLike,
    'cx:v/#': 'as it stands',
    max: idLike,
    min: idLike,
    majorUnit: idLike,
    minorUnit: idLike,
  },
}
export const chartStyleDecisions: Readonly<NameDecisions> = {
  copied:
    'cs:axisTitle cs:bodyPr cs:categoryAxis cs:chartArea cs:chartStyle cs:colorStyle cs:dataLabel cs:dataLabelCallout cs:dataPoint cs:dataPoint3D cs:dataPointLine cs:dataPointMarker cs:dataPointMarkerLayout cs:dataPointWireframe cs:dataTable cs:defRPr cs:downBar cs:dropLine cs:effectRef cs:errorBar cs:fillRef ' +
    'cs:floor cs:fontRef cs:gridlineMajor cs:gridlineMinor cs:hiLoLine cs:leaderLine cs:legend cs:lineWidthScale cs:lnRef cs:plotArea cs:plotArea3D cs:seriesAxis cs:seriesLine cs:spPr cs:styleClr cs:title cs:trendline cs:trendlineLabel cs:upBar cs:valueAxis cs:variation cs:wall',
  leftOut: 'cs:dataLabels cs:dataSeries cs:extLst cs:view3D',
  texts: {
    'cs:colorStyle/meth': idLike,
    'cs:lineWidthScale/#': /^[-+\d.eE]+$/,
    'cs:styleClr/val': idLike,
    mods: /^[A-Za-z ]{0,64}$/,
  },
}
export const diagramDecisions: Readonly<NameDecisions> = {
  copied:
    'dgm:adj dgm:adjLst dgm:alg dgm:animLvl dgm:animOne dgm:bg dgm:bulletEnabled dgm:chMax dgm:chPref dgm:choose dgm:colorsDef dgm:constr dgm:constrLst dgm:cxn dgm:cxnLst dgm:dataModel dgm:dir dgm:effectClrLst dgm:else dgm:fillClrLst dgm:forEach dgm:hierBranch dgm:if dgm:layoutDef dgm:layoutNode dgm:linClrLst dgm:orgChart dgm:param ' +
    'dgm:prSet dgm:presLayoutVars dgm:presOf dgm:pt dgm:ptLst dgm:relIds dgm:resizeHandles dgm:rule dgm:ruleLst dgm:scene3d dgm:shape dgm:sp3d dgm:spPr dgm:style dgm:styleDef dgm:styleLbl dgm:t dgm:txEffectClrLst dgm:txFillClrLst dgm:txLinClrLst dgm:txPr dgm:varLst dgm:whole dsp:cNvGrpSpPr dsp:cNvPr dsp:cNvSpPr dsp:dataModelExt ' +
    'dsp:drawing dsp:grpSp dsp:grpSpPr dsp:nvGrpSpPr dsp:nvSpPr dsp:sp dsp:spPr dsp:spTree dsp:style dsp:txBody dsp:txXfrm',
  leftOut:
    'dgm:cat dgm:catLst dgm:clrData dgm:colorsDefHdr dgm:colorsDefHdrLst dgm:desc dgm:ext dgm:extLst dgm:layoutDefHdr dgm:layoutDefHdrLst dgm:sampData dgm:styleData dgm:styleDefHdr dgm:styleDefHdrLst dgm:title dsp:extLst',
  texts: {
    'dgm:choose/name': idLike,
    'dgm:else/name': idLike,
    'dgm:forEach/name': idLike,
    'dgm:if/name': idLike,
    'dgm:layoutNode/name': idLike,
    'dgm:styleLbl/name': idLike,
    uniqueId: /^urn:(?:microsoft\.com|diagrams\.loki3\.com)[\w./-]*$/,
    minVer: /^https?:\/\/schemas\.openxmlformats\.org\/[\w./-]+$/,
    defStyle: 'left out',
    forName: idLike,
    refForName: idLike,
    presId: 'left out',
    'dgm:forEach/ref': idLike,
    arg: idLike,
    'dgm:if/val': idLike,
    'dgm:param/val': idLike,
    styleLbl: idLike,
    moveWith: idLike,
    presName: idLike,
    presStyleLbl: idLike,
    loTypeId: /^urn:agent-office:diagram:(?:down|right)$/,
    loCatId: 'left out',
    qsTypeId: 'left out',
    qsCatId: 'left out',
    csTypeId: 'left out',
    csCatId: 'left out',
    phldrT: 'left out',
    'r:dm': idLike,
    'r:lo': idLike,
    'r:qs': idLike,
    'r:cs': idLike,
    'r:blip': idLike,
    'dgm:shape/type': idLike,
    relId: idLike,
  },
}
