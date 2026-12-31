import { Schema } from 'effect'
import { element, type Element } from '@office/ooxml'
import { UserText } from '@office/core'
import { Margin } from '@office/draw'
import { Deck } from '../model/deck.ts'
import { toUnits } from '../model/ids.ts'
import { namespaces } from '../model/names.ts'
import { defaultTheme } from '../model/default-theme.ts'
import { emptyGroup } from '../model/new-slide.ts'
import { financeStyle, officeStyle } from '../model/office-table-style.ts'
import { bytesPart, treePart, type Part } from '../model/parts.ts'
import { referenceTo, relationTypes, type PartRelation } from '../model/relations.ts'
import { rootPart } from '../model/main-part.ts'
import {
  levels,
  masterBoxes,
  pageSize,
  templateLayouts,
  type TemplateBox,
  type TemplateLayout,
} from './template.data.ts'

const kinds = 'application/vnd.openxmlformats-officedocument.'
const scheme = (val: string, children: readonly Element[] = []): Element =>
  element('a:solidFill', {}, [element('a:schemeClr', { val }, children)])
const frame = (x: number, y: number, width: number, height: number): Element =>
  element('a:xfrm', {}, [
    element('a:off', { x: toUnits(x), y: toUnits(y) }),
    element('a:ext', { cx: toUnits(width), cy: toUnits(height) }),
  ])
const roots = { 'xmlns:a': namespaces.a, 'xmlns:r': namespaces.r, 'xmlns:p': namespaces.p } as const

const foot: readonly string[] = ['dt', 'ftr', 'sldNum']
const sample = { title: 'Click to edit Master title style', body: 'Click to edit Master text styles', ftr: '' } as const
function box(b: TemplateBox, number: number, master: boolean): Element {
  const settings = element(
    'a:bodyPr',
    master
      ? {
          vert: 'horz',
          lIns: 0,
          tIns: 0,
          rIns: 0,
          bIns: 0,
          rtlCol: '0',
          anchor: b.type === 'title' ? 'b' : foot.includes(b.type) ? 'ctr' : 't',
        }
      : b.anchor === undefined
        ? {}
        : { anchor: b.anchor },
    master
      ? [foot.includes(b.type) ? element('a:noAutofit') : element('a:normAutofit')]
      : b.anchor === undefined
        ? []
        : [element('a:normAutofit')],
  )
  const look =
    b.size === undefined && b.colour === undefined
      ? undefined
      : element('a:lvl1pPr', b.plain === true ? { marL: 0, indent: 0 } : {}, [
          b.plain === true ? element('a:buNone') : undefined,
          element('a:defRPr', { sz: b.size === undefined ? undefined : b.size * 100 }, [
            b.colour === undefined ? undefined : scheme(b.colour),
          ]),
        ])
  const footLook =
    master && foot.includes(b.type)
      ? element('a:lvl1pPr', { algn: b.type === 'dt' ? 'l' : b.type === 'ftr' ? 'ctr' : 'r' }, [
          element('a:defRPr', { sz: 1000 }, [scheme('accent5'), element('a:latin', { typeface: '+mn-lt' })]),
        ])
      : undefined
  const run = (text: string): Element =>
    element('a:r', {}, [element('a:rPr', { lang: 'en-US' }), element('a:t', {}, [text])])
  const field = (type: string, id: string, text: string): Element =>
    element('a:fld', { id, type }, [element('a:rPr', { lang: 'en-US' }), element('a:t', {}, [text])])
  const text =
    b.type === 'sldNum'
      ? [field('slidenum', '{B5D7F3A1-6C2E-4F49-8D10-3A9E5C7B2F61}', '‹#›')]
      : b.type === 'dt' || b.type === 'ftr'
        ? master
          ? []
          : [run(' ')]
        : [
            run(
              b.type === 'title' || b.type === 'ctrTitle'
                ? sample.title
                : b.type === 'subTitle'
                  ? 'Click to edit Master subtitle style'
                  : sample.body,
            ),
          ]
  const size = foot.includes(b.type) ? 'quarter' : undefined
  return element('p:sp', {}, [
    element('p:nvSpPr', {}, [
      element('p:cNvPr', { id: number, name: `${b.name} ${number - 1}` }),
      element('p:cNvSpPr', {}, [element('a:spLocks', { noGrp: '1' })]),
      element('p:nvPr', {}, [element('p:ph', { type: b.type === 'obj' ? undefined : b.type, sz: size, idx: b.idx })]),
    ]),
    element(
      'p:spPr',
      {},
      b.place === undefined
        ? []
        : [frame(...b.place), ...(master ? [element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')])] : [])],
    ),
    element('p:txBody', {}, [
      settings,
      element('a:lstStyle', {}, [look ?? footLook]),
      element('a:p', {}, [...text, element('a:endParaRPr', { lang: 'en-US' })]),
    ]),
  ])
}
const rule = (number: number, place: readonly [number, number, number, number], colour: string): Element =>
  element('p:sp', {}, [
    element('p:nvSpPr', {}, [
      element('p:cNvPr', { id: number, name: `Rule ${number - 1}` }),
      element('p:cNvSpPr'),
      element('p:nvPr', { userDrawn: '1' }),
    ]),
    element('p:spPr', {}, [
      frame(...place),
      element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')]),
      scheme(colour),
      element('a:ln', {}, [element('a:noFill')]),
    ]),
  ])
const background = (colour: string): Element =>
  element('p:bg', {}, [element('p:bgPr', {}, [scheme(colour), element('a:effectLst')])])
const sameColours = (): Element => element('p:clrMapOvr', {}, [element('a:masterClrMapping')])

function layoutTree(layout: TemplateLayout): Element {
  const boxes = [
    ...layout.boxes,
    ...(layout.foot
      ? masterBoxes.filter((b) => foot.includes(b.type)).map((b) => ({ ...b, idx: (b.idx ?? 0) + 8, place: undefined }))
      : []),
  ]
  return element(
    'p:sldLayout',
    { ...roots, type: layout.type, preserve: '1', showMasterSp: layout.foot ? undefined : '0' },
    [
      element('p:cSld', { name: layout.name }, [
        layout.background === undefined ? undefined : background(layout.background),
        element('p:spTree', {}, [
          ...emptyGroup(),
          ...boxes.map((b, i) => box(b, i + 2, false)),
          ...(layout.rule === undefined ? [] : [rule(boxes.length + 2, layout.rule, 'accent3')]),
        ]),
      ]),
      sameColours(),
    ],
  )
}
function masterTree(layoutPaths: readonly string[]): Element {
  const latin = (which: string): readonly Element[] => [
    element('a:latin', { typeface: `+${which}-lt` }),
    element('a:ea', { typeface: `+${which}-ea` }),
    element('a:cs', { typeface: `+${which}-cs` }),
  ]
  const level = (l: (typeof levels)[number], i: number): Element =>
    element(
      `a:lvl${i + 1}pPr`,
      {
        marL: toUnits(l.indent),
        indent: -toUnits(l.hanging),
        algn: 'l',
        defTabSz: 914_400,
        rtl: '0',
        eaLnBrk: '1',
        latinLnBrk: '0',
        hangingPunct: '1',
      },
      [
        element('a:lnSpc', {}, [element('a:spcPct', { val: 100_000 })]),
        element('a:spcBef', {}, [element('a:spcPts', { val: l.before * 100 })]),
        element('a:buClr', {}, [element('a:schemeClr', { val: 'accent3' })]),
        element('a:buFont', { typeface: 'Arial' }),
        element('a:buChar', { char: l.sign }),
        element('a:defRPr', { sz: l.size * 100, kern: 1200 }, [scheme('tx1'), ...latin('mn')]),
      ],
    )
  const other = (_: unknown, i: number): Element =>
    element(
      `a:lvl${i + 1}pPr`,
      { marL: i * 457_200, algn: 'l', defTabSz: 914_400, rtl: '0', eaLnBrk: '1', latinLnBrk: '0', hangingPunct: '1' },
      [element('a:defRPr', { sz: 1800, kern: 1200 }, [scheme('tx1'), ...latin('mn')])],
    )
  return element('p:sldMaster', roots, [
    element('p:cSld', {}, [
      element('p:bg', {}, [element('p:bgRef', { idx: 1001 }, [element('a:schemeClr', { val: 'bg1' })])]),
      element('p:spTree', {}, [
        ...emptyGroup(),
        ...masterBoxes.map((b, i) => box(b, i + 2, true)),
        rule(masterBoxes.length + 2, [48, 494, 864, 0.75], 'bg2'),
      ]),
    ]),
    element('p:clrMap', {
      bg1: 'lt1',
      tx1: 'dk1',
      bg2: 'lt2',
      tx2: 'dk2',
      accent1: 'accent1',
      accent2: 'accent2',
      accent3: 'accent3',
      accent4: 'accent4',
      accent5: 'accent5',
      accent6: 'accent6',
      hlink: 'hlink',
      folHlink: 'folHlink',
    }),
    element(
      'p:sldLayoutIdLst',
      {},
      layoutPaths.map((path, i) =>
        element('p:sldLayoutId', { id: 2_147_483_649 + i, 'r:id': referenceTo(relationTypes.layout, path) }),
      ),
    ),
    element('p:txStyles', {}, [
      element('p:titleStyle', {}, [
        element(
          'a:lvl1pPr',
          { algn: 'l', defTabSz: 914_400, rtl: '0', eaLnBrk: '1', latinLnBrk: '0', hangingPunct: '1' },
          [
            element('a:lnSpc', {}, [element('a:spcPct', { val: 95_000 })]),
            element('a:spcBef', {}, [element('a:spcPct', { val: 0 })]),
            element('a:buNone'),
            element('a:defRPr', { sz: 2600, b: '1', kern: 1200 }, [scheme('tx2'), ...latin('mj')]),
          ],
        ),
      ]),
      element('p:bodyStyle', {}, levels.map(level)),
      element('p:otherStyle', {}, levels.map(other)),
    ]),
  ])
}

const relation = (id: string, type: string, target: string): PartRelation => ({
  id,
  type,
  target,
  external: false,
  referenced: false,
})
export function emptyDeck(title: string): Deck {
  const main = 'ppt/presentation.xml',
    master = 'ppt/slideMasters/slideMaster1.xml',
    theme = 'ppt/theme/theme1.xml',
    tables = 'ppt/tableStyles.xml',
    core = 'docProps/core.xml',
    app = 'docProps/app.xml'
  const layouts = templateLayouts.map((layout, i) => ({
    path: `ppt/slideLayouts/slideLayout${i + 1}.xml`,
    tree: layoutTree(layout),
  }))
  const presentation = element('p:presentation', { ...roots, saveSubsetFonts: '1' }, [
    element('p:sldMasterIdLst', {}, [
      element('p:sldMasterId', { id: 2_147_483_648, 'r:id': referenceTo(relationTypes.master, master) }),
    ]),
    element('p:sldSz', { cx: toUnits(pageSize.width), cy: toUnits(pageSize.height) }),
    element('p:notesSz', { cx: 6_858_000, cy: 9_144_000 }),
  ])
  const parts = new Map<string, Part>([
    [
      rootPart,
      bytesPart('', new Uint8Array(), [
        relation('rId1', relationTypes.presentation, main),
        relation('rId2', relationTypes.coreProperties, core),
        relation('rId3', relationTypes.appProperties, app),
      ]),
    ],
    [
      main,
      treePart(`${kinds}presentationml.presentation.main+xml`, presentation, [
        relation('rId2', relationTypes.theme, theme),
        relation('rId3', relationTypes.tableStyles, tables),
      ]),
    ],
    [
      master,
      treePart(`${kinds}presentationml.slideMaster+xml`, masterTree(layouts.map((l) => l.path)), [
        relation('rId20', relationTypes.theme, theme),
      ]),
    ],
    [theme, treePart(`${kinds}theme+xml`, defaultTheme())],
    [
      tables,
      treePart(
        `${kinds}presentationml.tableStyles+xml`,
        element('a:tblStyleLst', { 'xmlns:a': namespaces.a, def: financeStyle }, [officeStyle(financeStyle)]),
      ),
    ],
    [
      core,
      treePart(
        'application/vnd.openxmlformats-package.core-properties+xml',
        element(
          'cp:coreProperties',
          {
            'xmlns:cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
            'xmlns:dc': 'http://purl.org/dc/elements/1.1/',
          },
          [element('dc:title', {}, [title])],
        ),
      ),
    ],
    [
      app,
      treePart(
        `${kinds}extended-properties+xml`,
        element('Properties', { xmlns: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties' }, [
          element('Application', {}, ['Agent Office']),
        ]),
      ),
    ],
    ...layouts.map((l): readonly [string, Part] => [
      l.path,
      treePart(`${kinds}presentationml.slideLayout+xml`, l.tree, [relation('rId1', relationTypes.master, master)]),
    ]),
  ])
  return new Deck({
    title: Schema.decodeUnknownSync(UserText)(title),
    savedTitle: title,
    main,
    slides: [],
    sections: [],
    parts,
    margin: new Margin(),
  })
}
