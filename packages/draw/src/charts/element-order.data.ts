export const orders: Readonly<Record<string, string>> = {
  'c:chartSpace':
    'c:date1904 c:lang c:roundedCorners mc:AlternateContent c:style c:clrMapOvr c:pivotSource c:protection c:chart c:spPr c:txPr c:externalData c:printSettings c:userShapes c:extLst',
  'c:chart':
    'c:title c:autoTitleDeleted c:pivotFmts c:view3D c:floor c:sideWall c:backWall c:plotArea c:legend c:plotVisOnly c:dispBlanksAs c:showDLblsOverMax c:extLst',
  'c:areaChart': 'c:grouping c:varyColors c:ser* c:dLbls c:dropLines c:axId* c:extLst',
  'c:lineChart':
    'c:grouping c:varyColors c:ser* c:dLbls c:dropLines c:hiLowLines c:upDownBars c:marker c:smooth c:axId* c:extLst',
  'c:barChart': 'c:barDir c:grouping c:varyColors c:ser* c:dLbls c:gapWidth c:overlap c:serLines* c:axId* c:extLst',
  'c:radarChart': 'c:radarStyle c:varyColors c:ser* c:dLbls c:axId* c:extLst',
  'c:trendline':
    'c:name c:spPr c:trendlineType c:order c:period c:forward c:backward c:intercept c:dispRSqr c:dispEq c:trendlineLbl c:extLst',
  'c:stockChart': 'c:ser* c:dLbls c:dropLines c:hiLowLines c:upDownBars c:axId* c:extLst',
  'c:scatterChart': 'c:scatterStyle c:varyColors c:ser* c:dLbls c:axId* c:extLst',
  'c:bubbleChart':
    'c:varyColors c:ser* c:dLbls c:bubble3D c:bubbleScale c:showNegBubbles c:sizeRepresents c:axId* c:extLst',
  'c:pieChart': 'c:varyColors c:ser* c:dLbls c:firstSliceAng c:extLst',
  'c:doughnutChart': 'c:varyColors c:ser* c:dLbls c:firstSliceAng c:holeSize c:extLst',
  'area series':
    'c:idx c:order c:tx c:spPr c:pictureOptions c:dPt* c:dLbls c:trendline* c:errBars* c:cat c:val c:extLst',
  'radar series': 'c:idx c:order c:tx c:spPr c:marker c:dPt* c:dLbls c:cat c:val c:extLst',
  'filled radar series': 'c:idx c:order c:tx c:spPr c:marker c:dPt* c:dLbls c:cat c:val c:extLst',
  'line series':
    'c:idx c:order c:tx c:spPr c:marker c:dPt* c:dLbls c:trendline* c:errBars c:cat c:val c:smooth c:extLst',
  'bar series':
    'c:idx c:order c:tx c:spPr c:invertIfNegative c:pictureOptions c:dPt* c:dLbls c:trendline* c:errBars c:cat c:val c:shape c:extLst',
  'pie series': 'c:idx c:order c:tx c:spPr c:explosion c:dPt* c:dLbls c:cat c:val c:extLst',
  'dots series':
    'c:idx c:order c:tx c:spPr c:marker c:dPt* c:dLbls c:trendline* c:errBars* c:xVal c:yVal c:smooth c:extLst',
  'bubble series':
    'c:idx c:order c:tx c:spPr c:invertIfNegative c:dPt* c:dLbls c:trendline* c:errBars* c:xVal c:yVal c:bubbleSize c:bubble3D c:extLst',
  'block series': 'c:idx c:order c:tx c:spPr c:dPt* c:dLbls c:cat c:val',
  'cx:chartSpace': 'cx:chartData cx:chart cx:spPr cx:txPr cx:clrMapOvr cx:fmtOvrs cx:printSettings cx:extLst',
  'cx:chartData': 'cx:externalData cx:data* cx:extLst',
  'cx:data': 'cx:strDim* cx:numDim* cx:extLst',
  'cx:strDim': 'cx:f cx:nf cx:lvl*',
  'cx:numDim': 'cx:f cx:nf cx:lvl*',
  'cx:chart': 'cx:title cx:plotArea cx:legend cx:extLst',
  'cx:title': 'cx:tx cx:spPr cx:txPr cx:offset cx:extLst',
  'cx:legend': 'cx:spPr cx:txPr cx:offset cx:extLst',
  'cx:plotArea': 'cx:plotAreaRegion cx:axis* cx:spPr cx:extLst',
  'cx:plotAreaRegion': 'cx:plotSurface cx:series* cx:extLst',
  'cx:plotSurface': 'cx:spPr cx:extLst',
  'cx:series':
    'cx:tx cx:spPr cx:valueColors cx:valueColorPositions cx:dataPt* cx:dataLabels cx:dataId cx:layoutPr cx:axisId* cx:extLst',
  'cx:dataPt': 'cx:spPr cx:extLst',
  'cx:dataLabels': 'cx:numFmt cx:spPr cx:txPr cx:visibility cx:separator cx:dataLabel* cx:dataLabelHidden* cx:extLst',
  'cx:dataLabel': 'cx:numFmt cx:spPr cx:txPr cx:visibility cx:separator cx:extLst',
  'c:catAx':
    'c:axId c:scaling c:delete c:axPos c:majorGridlines c:minorGridlines c:title c:numFmt c:majorTickMark c:minorTickMark c:tickLblPos c:spPr c:txPr c:crossAx c:crosses c:crossesAt c:auto c:lblAlgn c:lblOffset c:tickLblSkip c:tickMarkSkip c:noMultiLvlLbl c:extLst',
  'c:dateAx':
    'c:axId c:scaling c:delete c:axPos c:majorGridlines c:minorGridlines c:title c:numFmt c:majorTickMark c:minorTickMark c:tickLblPos c:spPr c:txPr c:crossAx c:crosses c:crossesAt c:auto c:lblOffset c:baseTimeUnit c:majorUnit c:majorTimeUnit c:minorUnit c:minorTimeUnit c:extLst',
  'c:valAx':
    'c:axId c:scaling c:delete c:axPos c:majorGridlines c:minorGridlines c:title c:numFmt c:majorTickMark c:minorTickMark c:tickLblPos c:spPr c:txPr c:crossAx c:crosses c:crossesAt c:crossBetween c:majorUnit c:minorUnit c:dispUnits c:extLst',
  'c:scaling': 'c:logBase c:orientation c:max c:min c:extLst',
  'c:title': 'c:tx c:layout c:overlay c:spPr c:txPr c:extLst',
  'c:legend': 'c:legendPos c:legendEntry* c:layout c:overlay c:spPr c:txPr c:extLst',
  'c:dLbls':
    'c:dLbl* c:delete c:numFmt c:spPr c:txPr c:dLblPos c:showLegendKey c:showVal c:showCatName c:showSerName c:showPercent c:showBubbleSize c:separator c:showLeaderLines c:leaderLines c:extLst',
  'c:dLbl':
    'c:idx c:delete c:layout c:tx c:numFmt c:spPr c:txPr c:dLblPos c:showLegendKey c:showVal c:showCatName c:showSerName c:showPercent c:showBubbleSize c:separator c:extLst',
  'c:dPt': 'c:idx c:invertIfNegative c:marker c:bubble3D c:explosion c:spPr c:pictureOptions c:extLst',
  'c:marker': 'c:symbol c:size c:spPr c:extLst',
  'c:upDownBars': 'c:gapWidth c:upBars c:downBars c:extLst',
  'c:upBars': 'c:spPr',
  'c:downBars': 'c:spPr',
  'c:dTable': 'c:showHorzBorder c:showVertBorder c:showOutline c:showKeys c:spPr c:txPr c:extLst',
  'c:spPr':
    'a:xfrm a:custGeom a:prstGeom a:noFill a:solidFill a:gradFill a:blipFill a:pattFill a:grpFill a:ln a:effectLst a:effectDag a:scene3d a:sp3d a:extLst',
  'a:ln':
    'a:noFill a:solidFill a:gradFill a:pattFill a:prstDash a:custDash a:round a:bevel a:miter a:headEnd a:tailEnd a:extLst',
  'a:rPr':
    'a:ln a:noFill a:solidFill a:gradFill a:blipFill a:pattFill a:grpFill a:effectLst a:effectDag a:highlight a:uLnTx a:uLn a:uFillTx a:uFill a:latin a:ea a:cs a:sym a:hlinkClick a:hlinkMouseOver a:rtl a:extLst',
}

export const eitherOr: readonly (readonly string[])[] = [
  ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill'],
  ['a:prstDash', 'a:custDash'],
  ['a:round', 'a:bevel', 'a:miter'],
  ['a:effectLst', 'a:effectDag'],
  ['c:crosses', 'c:crossesAt'],
  ['c:style', 'mc:AlternateContent'],
]
export const besideDeleted: ReadonlySet<string> = new Set(['c:idx', 'c:delete', 'c:dLbl*', 'c:extLst'])
