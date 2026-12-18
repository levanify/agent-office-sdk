export const rewrittenAttributes = ['lang', 'altLang', 'dirty', 'err', 'smtClean', 'smtId', 'noProof', 'bmk', 'kumimoji', 'bwMode', 'uiExpand', 'saltData', 'spinCount'] as const

export const usualValues: Readonly<Record<string, Readonly<Record<string, string>>>> = {
  'a:xfrm': { rot: '0', flipH: '0', flipV: '0' }, 'p:xfrm': { rot: '0', flipH: '0', flipV: '0' },
  'p:cNvPr': { descr: '', title: '', hidden: '0' },
  'p:ph': { type: 'obj', orient: 'horz', sz: 'full', idx: '0', hasCustomPrompt: '0' },
  'p:cNvSpPr': { txBox: '0' }, 'p:cNvPicPr': { preferRelativeResize: '1' }, 'p:nvPr': { isPhoto: '0', userDrawn: '0' },
  'a:tc': { gridSpan: '1', rowSpan: '1', hMerge: '0', vMerge: '0' },
  'a:tcPr': { marL: '91440', marR: '91440', marT: '45720', marB: '45720', anchor: 't', anchorCtr: '0', vert: 'horz', horzOverflow: 'clip' },
  'a:tblPr': { rtl: '0', firstRow: '0', firstCol: '0', lastRow: '0', lastCol: '0', bandRow: '0', bandCol: '0' },
  'a:pPr': { lvl: '0' }, 'a:srcRect': { l: '0', t: '0', r: '0', b: '0' }, 'a:fillRect': { l: '0', t: '0', r: '0', b: '0' },
  'a:tile': { tx: '0', ty: '0', sx: '100000', sy: '100000', flip: 'none', algn: 'tl' }, 'a:lin': { ang: '0', scaled: '0' }, 'a:buAutoNum': { startAt: '1' },
  'a:outerShdw': { blurRad: '0', dist: '0', dir: '0', sx: '100000', sy: '100000', kx: '0', ky: '0', rotWithShape: '1', algn: 'b' },
  'a:headEnd': { type: 'none', w: 'med', len: 'med' }, 'a:tailEnd': { type: 'none', w: 'med', len: 'med' }, 'a:prstDash': { val: 'solid' },
  'a:hlinkClick': { invalidUrl: '', action: '', tgtFrame: '', tooltip: '', history: '1', highlightClick: '0', endSnd: '0' },
  'p:sld': { show: '1', showMasterSp: '1', showMasterPhAnim: '1' }, 'p:sldLayout': { showMasterSp: '1', showMasterPhAnim: '1', matchingName: '', type: 'cust', preserve: '0', userDrawn: '0' }, 'p:sldMaster': { preserve: '0', showMasterSp: '1', showMasterPhAnim: '1' },
  'p:transition': { spd: 'fast', advClick: '1' }, 'p:graphicFrameLocks': { noGrp: '0' }, 'a:spLocks': { noGrp: '0' },
  'c:majorTickMark': { val: 'cross' }, 'c:minorTickMark': { val: 'cross' }, 'c:tickLblPos': { val: 'nextTo' }, 'c:lblOffset': { val: '100%' }, 'c:barDir': { val: 'col' }, 'c:gapWidth': { val: '150' }, 'c:legendPos': { val: 'r' }, 'c:crosses': { val: 'autoZero' },
}

export const nothingWhenEmpty = [
  'a:extLst', 'p:extLst', 'c:extLst', 'a:lstStyle', 'a:avLst', 'a:rPr', 'a:pPr', 'a:endParaRPr', 'a:srcRect', 'a:fillRect', 'a:tcPr', 'a:spLocks', 'a:picLocks', 'a:cxnSpLocks', 'a:graphicFrameLocks', 'a:grpSpLocks', 'a:gdLst', 'a:ahLst', 'a:cxnLst', 'a:headEnd', 'a:tailEnd', 'a:prstDash',
  'p:custDataLst', 'p:tmLst', 'p:clrMapOvr', 'a:masterClrMapping', 'a:objectDefaults', 'a:extraClrSchemeLst', 'p:hf', 'c:printSettings', 'c:lang', 'c:roundedCorners', 'c:date1904',
] as const

export const rewrittenExtensions = [
  '{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}', '{28A0092B-C50C-407E-A947-70E740481C1C}', '{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}', '{D42A27DB-BD31-4B8C-83A1-F6EECF244321}', '{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}', '{9D8B030D-6E8A-4147-A177-3AD203B41FA5}',
  '{909E8E84-426E-40DD-AFC4-6F175D3DCCD1}', '{91240B29-F687-4F45-9708-019B960494DF}', '{AF507438-7753-43E0-B8FC-AC1667EBCBE1}', '{53640926-AAD7-44D8-BBD7-CCE9431645EC}', '{EFAFB233-063F-42B5-8137-9DF3F51BA10A}', '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}', '{2D200454-40CA-4A62-9FC3-DE9A4176ACB9}',
  '{C3380CC4-5D6E-409C-BE32-E72D297353CC}', '{B8E6D3F1-0B4F-4F0D-9D55-0F2B8F1B2A11}',
] as const

export const choices = [
  ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill'], ['a:custGeom', 'a:prstGeom'], ['a:effectLst', 'a:effectDag'], ['a:noAutofit', 'a:normAutofit', 'a:spAutoFit'],
  ['a:buNone', 'a:buAutoNum', 'a:buChar', 'a:buBlip'], ['a:buClrTx', 'a:buClr'], ['a:buSzTx', 'a:buSzPct', 'a:buSzPts'], ['a:buFontTx', 'a:buFont'], ['a:tile', 'a:stretch'],
] as const
export const replacedFonts: Readonly<Record<string, string>> = { Courier: 'Courier New' }
