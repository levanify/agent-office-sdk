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
import { mayOpen } from '@office/draw'
import { kindOfRelation, readReference } from './relations.ts'

const idLike = /^[-\w.:{}+]{1,64}$/,
  time = /^(?:-?\d+|indefinite|media)$/,
  towards = /^(?:[lrud]{1,2}|center)$/,
  number = /^\d{1,12}$/
const formula =
  /^(?:[-+*/^%(),.\s\d]|#?ppt_[xywhcr]\b|\$|\b(?:abs|acos|asin|atan|ceil|cos|cosh|deg|exp|floor|if|ln|log|max|min|rad|rand|sin|sinh|sqrt|tan|tanh|pi|e|visible|hidden|none|solid|true|false|on|off|bold|normal|italic|inherit|auto|bg1|bg2|tx1|tx2)\b)*$/i
const effect =
  /^(?:(?:barn|blinds|box|checkerboard|circle|diamond|dissolve|fade|image|pixelate|plus|randombar|slide|stretch|strips|wedge|wheel|wipe)(?:\((?:in|out|vertical|horizontal|across|center|left|right|up|down|inVertical|inHorizontal|outVertical|outHorizontal|(?:fromT|fromB|fromL|fromR|(?:down|up)(?:Left|Right))\w{0,8}|\d)\))?;?\s?)*$/i
const relation = (said: string): string | undefined => {
  const r = readReference(said)
  return r !== undefined && (!r.external || (kindOfRelation(r.type) === 'hyperlink' && mayOpen(r.target)))
    ? said
    : undefined
}

export const presentationDecisions: Readonly<NameDecisions> = {
  copied:
    'p:anim p:animClr p:animEffect p:animMotion p:animRot p:animScale p:attrName p:attrNameLst p:bg p:bgPr p:bgRef p:bldAsOne p:bldDgm p:bldGraphic p:bldLst p:bldP p:bldSub p:blinds p:blipFill p:bodyStyle p:boolVal p:by p:cBhvr p:cNvCxnSpPr p:cNvGraphicFramePr p:cNvGrpSpPr p:cNvPicPr p:cNvPr p:cNvSpPr p:cSld p:cTn p:charRg p:checker ' +
    'p:childTnLst p:circle p:clrMap p:clrMapOvr p:clrVal p:comb p:cond p:cover p:cut p:cxnSp p:defaultTextStyle p:diamond p:dissolve p:endCondLst p:endSync p:excl p:ext p:extLst p:fade p:fltVal p:from p:graphicEl p:graphicFrame p:grpSp p:grpSpPr p:hf p:hsl p:intVal p:iterate p:newsflash p:nextCondLst p:notesSz p:nvCxnSpPr p:nvGraphicFramePr ' +
    'p:nvGrpSpPr p:nvPicPr p:nvPr p:nvSpPr p:oleChartEl p:otherStyle p:pRg p:par p:ph p:pic p:plus p:presentation p:prevCondLst p:progress p:pull p:push p:rCtr p:random p:randomBar p:rgb p:rtn p:seq p:set p:sld p:sldId p:sldIdLst p:sldLayout p:sldLayoutId p:sldLayoutIdLst p:sldMaster p:sldMasterId p:sldMasterIdLst p:sldSz p:sldTgt p:sp p:spPr ' +
    'p:spTgt p:spTree p:split p:stCondLst p:strVal p:strips p:style p:subSp p:subTnLst p:tav p:tavLst p:tgtEl p:timing p:titleStyle p:tmAbs p:tmPct p:tmpl p:tmplLst p:tn p:tnLst p:to p:transition p:txBody p:txEl p:txStyles p:val p:wedge p:wheel p:wipe p:xfrm p:zoom p14:conveyor p14:doors p14:ferris p14:flash p14:flip p14:flythrough p14:gallery ' +
    'p14:glitter p14:honeycomb p14:pan p14:prism p14:reveal p14:ripple p14:section p14:sectionLst p14:shred p14:sldId p14:sldIdLst p14:switch p14:vortex p14:warp p14:wheelReverse p14:window p15:prstTrans',
  leftOut:
    'p:audio p:bldOleChart p:bold p:boldItalic p:browse p:cMediaNode p:cSldViewPr p:cViewPr p:clrMru p:cm p:cmAuthor p:cmAuthorLst p:cmLst p:cmd p:contentPart p:control p:controls p:custData p:custDataLst p:custShow p:custShowLst p:embed p:embeddedFont p:embeddedFontLst p:endSnd p:font p:gridSpacing p:guide p:guideLst p:handoutMaster ' +
    'p:handoutMasterId p:handoutMasterIdLst p:htmlPubPr p:inkTgt p:italic p:kinsoku p:kiosk p:link p:modifyVerifier p:normalViewPr p:notes p:notesMaster p:notesMasterId p:notesMasterIdLst p:notesStyle p:notesTextViewPr p:notesViewPr p:oleObj p:origin p:outlineViewPr p:penClr p:photoAlbum p:pos p:present p:presentationPr p:prnPr p:regular ' +
    'p:restoredLeft p:restoredTop p:scale p:showPr p:sldAll p:sldLst p:sldRg p:sldSyncPr p:slideViewPr p:snd p:sndAc p:sndTgt p:sorterViewPr p:stSnd p:tag p:tagLst p:tags p:text p:video p:viewPr p:webPr p14:bmk p14:bmkLst p14:bmkTgt p14:browseMode p14:cNvContentPartPr p14:cNvPr p14:creationId p14:defaultImageDpi p14:discardImageEditData ' +
    'p14:extLst p14:fade p14:laserClr p14:laserTraceLst p14:media p14:modId p14:nullEvt p14:nvContentPartPr p14:nvPr p14:pauseEvt p14:playEvt p14:resumeEvt p14:sectionPr p14:seekEvt p14:showEvtLst p14:showMediaCtrls p14:stopEvt p14:tracePt p14:tracePtLst p14:triggerEvt p14:trim p14:xfrm p15:chartTrackingRefBased p15:clr ' +
    'p15:extLst p15:guide p15:notesGuideLst p15:parentCm p15:presenceInfo p15:sldGuideLst p15:threadingInfo',
  texts: {
    'office:id': idLike,
    'office:refit': /^1$/,
    'office:minFont': number,
    'r:id': relation,
    'r:embed': relation,
    'r:link': 'left out',
    'r:pict': relation,
    'r:dm': relation,
    'r:lo': relation,
    'r:qs': relation,
    'r:cs': relation,
    'r:blip': relation,
    'p:cSld/name': textForAll,
    'p:sldLayout/matchingName': 'left out',
    'p14:section/name': (said) => textForAll(said) ?? 'Section',
    'p:ext/uri': idLike,
    'p:attrName/#': /^[a-z][\w.]{0,39}$/i,
    'p:anim/by': formula,
    'p:anim/from': formula,
    'p:anim/to': formula,
    'p:strVal/val': formula,
    'p:tav/fmla': formula,
    'p:tav/tm': time,
    'p:cBhvr/from': formula,
    'p:cBhvr/to': formula,
    'p:cBhvr/by': formula,
    'p:cBhvr/rctx': /^(?:PPT|IE)$/,
    'p:animEffect/filter': effect,
    'p:animEffect/prLst': 'left out',
    'p:animMotion/path': /^[MLCZE\d.\s,+-]*$/i,
    'p:animMotion/ptsTypes': /^[AFTS\s]*$/i,
    dur: time,
    repeatCount: time,
    repeatDur: time,
    delay: time,
    advAuto: time,
    advTm: number,
    'p14:dur': number,
    'p:cTn/tmFilter': /^[\d.,;\s]*$/,
    'p:cTn/evtFilter': /^cancelBubble$/,
    'p:cTn/display': /^[01]$/,
    'p:tmAbs/val': time,
    spid: number,
    'p:cover/dir': towards,
    'p:pull/dir': towards,
    'p14:ripple/dir': towards,
    'p15:prstTrans/prst': /^[a-z]{1,32}$/i,
  },
}
const oneSign = /^.{0,2}$/su
const formulaDecisions: Readonly<NameDecisions> = {
  copied:
    'm:acc m:accPr m:aln m:alnScr m:argPr m:argSz m:bar m:barPr m:baseJc m:begChr m:borderBox m:borderBoxPr m:box m:boxPr m:brk m:cGp m:cGpRule m:cSp m:chr m:count m:ctrlPr m:d m:dPr m:deg m:degHide m:den m:diff m:e m:endChr m:eqArr m:eqArrPr m:f m:fName m:fPr m:func m:funcPr m:groupChr m:groupChrPr m:grow m:hideBot m:hideLeft m:hideRight m:hideTop ' +
    'm:jc m:lim m:limLoc m:limLow m:limLowPr m:limUpp m:limUppPr m:lit m:m m:mPr m:maxDist m:mc m:mcJc m:mcPr m:mcs m:mr m:nary m:naryPr m:noBreak m:nor m:num m:oMath m:oMathPara m:oMathParaPr m:objDist m:opEmu m:phant m:phantPr m:plcHide m:pos m:r m:rPr m:rSp m:rSpRule m:rad m:radPr m:sPre m:sPrePr m:sSub m:sSubPr m:sSubSup m:sSubSupPr m:sSup m:sSupPr ' +
    'm:scr m:sepChr m:show m:shp m:strikeBLTR m:strikeH m:strikeTLBR m:strikeV m:sty m:sub m:subHide m:sup m:supHide m:t m:transp m:type m:vertJc m:zeroAsc m:zeroDesc m:zeroWid',
  leftOut:
    'm:brkBin m:brkBinSub m:defJc m:dispDef m:intLim m:interSp m:intraSp m:lMargin m:mathFont m:mathPr m:naryLim m:postSp m:preSp m:rMargin m:smallFrac m:wrapIndent m:wrapRight',
  texts: {
    'm:t/#': 'as it stands',
    'm:begChr/m:val': oneSign,
    'm:chr/m:val': oneSign,
    'm:endChr/m:val': oneSign,
    'm:sepChr/m:val': oneSign,
  },
}
export const presentationPrefixes = ['p', 'p14', 'p15', 'm'] as const
export const allowedInDecks = (): AllowedNames =>
  new AllowedNames([
    presentationDecisions,
    formulaDecisions,
    chartDecisions,
    chartStyleDecisions,
    newChartDecisions,
    diagramDecisions,
    drawingDecisions,
  ])
