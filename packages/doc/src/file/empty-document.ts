import { Schema } from 'effect'
import { Margin } from '@office/draw'
import { element, type Element } from '@office/ooxml'
import { Doc } from '../model/doc.ts'
import { blockNumbered, PartPath } from '../model/ids.ts'
import { contentTypes, declared, namespaces, relationTypes, type Part } from '../model/parts.ts'
import { standardStyles } from '../model/standard-styles.data.ts'
import { styleElement, tableStyles } from '../model/standard-styles.ts'
import { seated } from '../model/story.ts'
import { readTheme } from '../model/theme.ts'
import { setting } from '../model/tree.ts'
import { body, page, templateColours, templateFont } from './template.data.ts'

const main = 'word/document.xml'
function themeTree(): Element {
  const plain = element('a:solidFill', {}, [element('a:schemeClr', { val: 'phClr' })]),
    none = element('a:effectStyle', {}, [element('a:effectLst')])
  const line = (width: number): Element =>
    element('a:ln', { w: width, cap: 'flat', cmpd: 'sng', algn: 'ctr' }, [
      plain,
      element('a:prstDash', { val: 'solid' }),
      element('a:miter', { lim: 800_000 }),
    ])
  const font = (name: string): Element =>
    element(name, {}, [
      element('a:latin', { typeface: templateFont }),
      element('a:ea', { typeface: '' }),
      element('a:cs', { typeface: '' }),
    ])
  return element('a:theme', { 'xmlns:a': namespaces.a, name: 'Calm Finance' }, [
    element('a:themeElements', {}, [
      element(
        'a:clrScheme',
        { name: 'Calm Finance' },
        templateColours.map(([name, val]) => element(`a:${name}`, {}, [element('a:srgbClr', { val })])),
      ),
      element('a:fontScheme', { name: 'Calm Finance' }, [font('a:majorFont'), font('a:minorFont')]),
      element('a:fmtScheme', { name: 'Calm Finance' }, [
        element('a:fillStyleLst', {}, [plain, plain, plain]),
        element('a:lnStyleLst', {}, [line(9_525), line(12_700), line(19_050)]),
        element('a:effectStyleLst', {}, [none, none, none]),
        element('a:bgFillStyleLst', {}, [plain, plain, plain]),
      ]),
    ]),
    element('a:objectDefaults'),
    element('a:extraClrSchemeLst'),
  ])
}
function stylesTree(theme: Element): Element {
  const colours = readTheme(theme),
    fonts = element('w:rFonts', {
      'w:asciiTheme': 'minorHAnsi',
      'w:eastAsiaTheme': 'minorEastAsia',
      'w:hAnsiTheme': 'minorHAnsi',
      'w:cstheme': 'minorBidi',
    })
  return element('w:styles', declared('w'), [
    element('w:docDefaults', {}, [
      element('w:rPrDefault', {}, [
        element('w:rPr', {}, [
          fonts,
          setting('w:sz', body.size),
          setting('w:szCs', body.size),
          element('w:lang', { 'w:val': 'en-GB', 'w:eastAsia': 'zh-CN', 'w:bidi': 'ar-SA' }),
        ]),
      ]),
      element('w:pPrDefault', {}, [
        element('w:pPr', {}, [
          element('w:spacing', {
            'w:before': body.before,
            'w:after': body.after,
            'w:line': body.line,
            'w:lineRule': 'auto',
          }),
        ]),
      ]),
    ]),
    ...standardStyles.map((s) => styleElement(s, colours)),
    ...tableStyles(colours),
    element('w:style', { 'w:type': 'numbering', 'w:default': '1', 'w:styleId': 'NoList' }, [
      setting('w:name', 'No List'),
      setting('w:uiPriority', 99),
      element('w:semiHidden'),
      element('w:unhideWhenUsed'),
    ]),
  ])
}
const settingsTree = (): Element =>
  element('w:settings', declared('w'), [
    element('w:zoom', { 'w:percent': 100 }),
    setting('w:defaultTabStop', 720),
    setting('w:characterSpacingControl', 'doNotCompress'),
    element(
      'w:compat',
      {},
      [
        ['compatibilityMode', '15'],
        ['overrideTableStyleFontSizeAndJustification', '1'],
        ['enableOpenTypeFeatures', '1'],
        ['doNotFlipMirrorIndents', '1'],
        ['differentiateMultirowTableHeaders', '1'],
      ].map(([name, value]) =>
        element('w:compatSetting', {
          'w:name': name,
          'w:uri': 'http://schemas.microsoft.com/office/word',
          'w:val': value,
        }),
      ),
    ),
    element('w:themeFontLang', { 'w:val': 'en-GB' }),
    element('w:decimalSymbol', { 'w:val': '.' }),
    element('w:listSeparator', { 'w:val': ',' }),
  ])
export function emptyDocument(title: string): Doc {
  let count = 0
  const theme = themeTree(),
    empty = { kind: 'bytes', bytes: new Uint8Array() } as const
  const section = element('w:sectPr', {}, [
    element('w:pgSz', { 'w:w': page.width, 'w:h': page.height }),
    element('w:pgMar', {
      'w:top': page.top,
      'w:right': page.side,
      'w:bottom': page.top,
      'w:left': page.side,
      'w:header': page.head,
      'w:footer': page.head,
      'w:gutter': 0,
    }),
    element('w:cols', { 'w:space': 720 }),
  ])
  const part = (type: string, tree: Element, relations: Part['relations'] = []): Part => ({
      type,
      relations,
      content: { kind: 'tree', tree },
    }),
    relate = (n: number, type: string, target: string) => ({ id: `rId${n}`, type, target, external: false })
  const parts = new Map<string, Part>([
    ['', { type: '', relations: [relate(1, relationTypes.document, main)], content: empty }],
    [
      main,
      part(
        contentTypes.document,
        seated(element('w:document', declared('w', 'r'), [element('w:body', {}, [element('w:p'), section])]), () =>
          blockNumbered(++count),
        ),
        [
          relate(1, relationTypes.styles, 'word/styles.xml'),
          relate(2, relationTypes.settings, 'word/settings.xml'),
          relate(3, relationTypes.theme, 'word/theme/theme1.xml'),
        ],
      ),
    ],
    ['word/settings.xml', part(contentTypes.settings, settingsTree())],
    ['word/styles.xml', part(contentTypes.styles, stylesTree(theme))],
    ['word/theme/theme1.xml', part(contentTypes.theme, theme)],
  ])
  return new Doc({
    title,
    savedTitle: '',
    main: Schema.decodeUnknownSync(PartPath)(main),
    parts,
    originals: new Map(),
    margin: new Margin(),
  })
}
