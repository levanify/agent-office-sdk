import { drawText, layoutText, partOf, plainParagraph, rectangle, shadeOf, type Bullet, type ChartTheme, type FontBook, type Frame, type Instruction, type LineSpacing, type Paragraph, type TextRun } from '@office/draw'
import { attribute, child, childrenOf, elementsOf, numberAt, shareAt, textOf, type Element } from '@office/ooxml'

export interface TextWork { readonly theme: ChartTheme; readonly fonts: FontBook; readonly note: (text: string) => void; readonly linked: string | undefined }
interface Settings { readonly find: (name: string) => Element | undefined; readonly number: (name: string) => number | undefined; readonly said: (name: string) => string | undefined }
const usualSize = 11, perPoint = 12_700
const settingsIn = (holders: readonly (Element | undefined)[]): Settings => {
  const first = <T>(of: (e: Element | undefined) => T | undefined): T | undefined => { for (const e of holders) { const found = of(e); if (found !== undefined) return found } return undefined }
  return { find: (name) => first((e) => child(e, name)), number: (name) => first((e) => numberAt(e, name)), said: (name) => first((e) => attribute(e, name)) }
}
const isOn = (said: string | undefined): boolean => said === '1' || said === 'true'
const underlines: ReadonlyMap<string, NonNullable<TextRun['underline']>> = new Map([['dbl', 'double'], ['heavy', 'heavy'], ['dotted', 'dotted'], ['dash', 'dashed'], ['wavy', 'wavy']])
function familyOf(face: string | undefined, { heading, body }: ChartTheme, usual: string): string { return face === undefined || face === '' ? usual : face.startsWith('+mj') ? heading : face.startsWith('+mn') ? body : face }

function runOf(text: string, own: readonly (Element | undefined)[], fontRef: Element | undefined, { theme, note }: TextWork): TextRun {
  const { find, number, said } = settingsIn(own), plain = find('a:solidFill'), hidden = own.some((e) => child(e, 'a:noFill') !== undefined) && plain === undefined, underline = said('u'), strike = said('strike'), cap = said('cap'), raise = own.map((e) => shareAt(e, 'baseline')).find((n) => n !== undefined) ?? 0
  if (find('a:gradFill') !== undefined || find('a:pattFill') !== undefined || find('a:blipFill') !== undefined) note('Text with a gradient, a pattern or a picture is drawn in one colour')
  const line = find('a:ln')
  if (line !== undefined && child(line, 'a:noFill') === undefined && line.children.length > 0) note('Text with an outline is drawn without it')
  if ((find('a:effectLst')?.children.length ?? 0) > 0) note('Text with a shadow or a glow is drawn without it')
  const ink = shadeOf(plain, theme) ?? shadeOf(fontRef, theme) ?? { colour: `#${(theme.colours.get('dk1') ?? '000000').replace('#', '')}`, opacity: 1 }, opacity = hidden ? 0 : ink.opacity
  return {
    text, font: { family: familyOf(attribute(find('a:latin'), 'typeface'), theme, attribute(fontRef, 'idx') === 'major' ? theme.heading : theme.body), bold: isOn(said('b')), italic: isOn(said('i')) }, size: (number('sz') ?? usualSize * 100) / 100, colour: ink.colour,
    ...(opacity === 1 ? {} : { opacity }), ...(underline === undefined || underline === 'none' ? {} : { underline: underlines.get(underline) ?? 'single' }), ...(strike === 'sngStrike' ? { strike: 'single' as const } : strike === 'dblStrike' ? { strike: 'double' as const } : {}),
    ...(cap === 'all' || cap === 'small' ? { caps: cap } : {}), ...(raise === 0 ? {} : { raise }), ...(number('spc') === undefined ? {} : { spacing: (number('spc') ?? 0) / 100 }),
  }
}
const aligns: ReadonlyMap<string, Paragraph['align']> = new Map([['ctr', 'center'], ['r', 'right'], ['just', 'justify'], ['justLow', 'justify'], ['dist', 'distributed'], ['thaiDist', 'distributed']])
const spacingIn = (e: Element | undefined): LineSpacing | undefined => {
  const share = shareAt(child(e, 'a:spcPct'), 'val'), exact = numberAt(child(e, 'a:spcPts'), 'val')
  return share !== undefined ? { kind: 'percent', value: share * 100 } : exact !== undefined ? { kind: 'exactly', value: exact / 100 } : undefined
}
const numberEnds: ReadonlyMap<string, (n: number) => string> = new Map([['arabicPeriod', (n: number) => `${n}.`], ['arabicParenR', (n: number) => `${n})`], ['arabicParenBoth', (n: number) => `(${n})`], ['arabicPlain', (n: number) => String(n)]])
function bulletOf({ find }: Settings, run: TextRun, count: number, { theme, note }: TextWork): Bullet | undefined {
  const sign = attribute(find('a:buChar'), 'char'), auto = find('a:buAutoNum'), scheme = attribute(auto, 'type') ?? 'arabicPeriod', written = numberEnds.get(scheme), number = (numberAt(auto, 'startAt') ?? 1) + count, colour = shadeOf(find('a:buClr'), theme)?.colour
  if (find('a:buBlip') !== undefined) note('A bullet that is a picture is drawn as a dot')
  if (auto !== undefined && written === undefined) note('A list with letters or Roman numbers is drawn with 1, 2, 3')
  const text = auto === undefined ? sign ?? (find('a:buBlip') === undefined ? undefined : '•') : (written ?? ((n: number) => `${n}.`))(number)
  return text === undefined ? undefined : { text, font: { family: familyOf(attribute(find('a:buFont'), 'typeface'), theme, run.font.family), bold: auto !== undefined && run.font.bold, italic: false }, size: run.size * (shareAt(find('a:buSzPct'), 'val') ?? 1), colour: colour ?? run.colour }
}
function paragraphsOf(body: Element, fontRef: Element | undefined, work: TextWork): readonly Paragraph[] {
  const all = childrenOf(body, 'a:p'), list = child(body, 'a:lstStyle'), counts = new Map<number, number>()
  return (work.linked === undefined ? all : all.slice(0, 1)).map((p) => {
    const own = child(p, 'a:pPr'), level = numberAt(own, 'lvl') ?? 0, usual = child(list, `a:lvl${level + 1}pPr`) ?? child(list, 'a:defPPr'), settings = settingsIn([own, usual]), look = (rPr: Element | undefined): readonly (Element | undefined)[] => [rPr, child(usual, 'a:defRPr')]
    const pieces = elementsOf(p).filter((e) => e.name === 'a:r' || e.name === 'a:fld' || e.name === 'a:br'), end = runOf('', look(child(p, 'a:endParaRPr') ?? child(pieces[0], 'a:rPr')), fontRef, work)
    if (elementsOf(p).some((e) => e.name === 'a14:m' || e.name === 'mc:AlternateContent')) work.note('A formula in a text is not drawn')
    const runs = work.linked === undefined ? pieces.map((e) => runOf(e.name === 'a:br' ? '\v' : textOf(child(e, 'a:t')), look(child(e, 'a:rPr')), fontRef, work)) : [runOf(work.linked, look(child(pieces[0], 'a:rPr')), fontRef, work)]
    const first = runs.find((r) => r.text !== '') ?? end, isEmpty = runs.every((r) => r.text === ''), numbered = !isEmpty && settings.find('a:buAutoNum') !== undefined, count = counts.get(level) ?? 0
    if (!isEmpty) counts.set(level, numbered ? count + 1 : 0)
    const bullet = isEmpty || child(own, 'a:buNone') !== undefined ? undefined : bulletOf(settings, first, count, work), left = (settings.number('marL') ?? 0) / perPoint, gap = (name: string): number => { const s = spacingIn(settings.find(name)); return s === undefined ? 0 : s.kind === 'percent' ? s.value / 100 * first.size * 1.2 : s.value }
    const isBackwards = isOn(settings.said('rtl')), align = aligns.get(settings.said('algn') ?? 'l') ?? 'left'
    return plainParagraph(runs.length === 0 ? [] : runs, {
      empty: { font: end.font, size: end.size }, align: isBackwards && align === 'left' ? 'right' : isBackwards && align === 'right' ? 'left' : align, left, right: (settings.number('marR') ?? 0) / perPoint, first: Math.max((settings.number('indent') ?? 0) / perPoint, -left),
      line: spacingIn(settings.find('a:lnSpc')) ?? { kind: 'percent', value: 100 }, before: gap('a:spcBef'), after: gap('a:spcAft'), tabEvery: 72, rightToLeft: isBackwards, ...(bullet === undefined ? {} : { bullet }),
    })
  })
}
const straight: ReadonlySet<string> = new Set(['horz', 'vert', 'vert270'])
export function shapeText(shape: Element, frame: Frame, work: TextWork): readonly Instruction[] {
  const body = partOf(shape, 'txBody'), box = child(body, 'a:bodyPr'), inset = (name: string, usual: number): number => (numberAt(box, name) ?? usual) / perPoint, left = inset('lIns', 91_440), top = inset('tIns', 45_720), vert = attribute(box, 'vert') ?? 'horz', fit = child(box, 'a:normAutofit')
  const paragraphs = body === undefined ? [] : paragraphsOf(body, child(partOf(shape, 'style'), 'a:fontRef'), work)
  if (paragraphs.every((p) => p.runs.every((r) => r.text === ''))) return []
  if (!straight.has(vert)) work.note('Text that stands letter under letter is drawn across')
  if ((numberAt(box, 'rot') ?? 0) !== 0) work.note('Text that is turned inside its shape is drawn straight')
  if ((attribute(child(box, 'a:prstTxWarp'), 'prst') ?? 'textNoShape') !== 'textNoShape') work.note('Text that follows a curve is drawn straight')
  const anchor = attribute(box, 'anchor'), columns = numberAt(box, 'numCol') ?? 1, inside = { x: frame.x + left, y: frame.y + top, width: Math.max(1, frame.width - left - inset('rIns', 91_440)), height: Math.max(0, frame.height - top - inset('bIns', 45_720)) }
  const drawn = drawText(layoutText(paragraphs, {
    frame: inside, wrap: attribute(box, 'wrap') !== 'none', anchor: anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : 'top', centred: isOn(attribute(box, 'anchorCtr')), turn: vert === 'vert' ? 90 : vert === 'vert270' ? 270 : 0,
    ...(columns > 1 ? { columns: { count: columns, gap: inset('spcCol', 0) } } : {}), ...(fit === undefined ? {} : { scale: { font: shareAt(fit, 'fontScale') ?? 1, spacing: shareAt(fit, 'lnSpcReduction') ?? 0 } }),
  }, work.fonts))
  return attribute(box, 'vertOverflow') === 'clip' ? [{ kind: 'clip', path: rectangle(frame.x, frame.y, frame.width, frame.height), inside: drawn }] : drawn
}
