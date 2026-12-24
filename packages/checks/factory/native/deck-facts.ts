import type { PlainElement } from '../../src/engines/plain-xml.ts'
import { chartFacts } from './chart-facts.ts'
import { buildFacts, diagramFacts, transitionFacts } from './motion-facts.ts'
import {
  attribute,
  child,
  children,
  colourOf,
  elements,
  every,
  type Facts,
  flag,
  local,
  Noted,
  numberOf,
  Package,
  points,
  words,
  textOr,
} from './parts.ts'

const spoken = (body: PlainElement | undefined): string =>
  children(body, 'p')
    .map((one) =>
      elements(one)
        .map((its) =>
          ['r', 'fld'].includes(local(its.name)) ? words(child(its, 't')) : local(its.name) === 'br' ? '\v' : '',
        )
        .join(''),
    )
    .join('\n')
const flips = (place: PlainElement | undefined): string =>
  textOr(
    [flag(attribute(place, 'flipH')) ? 'across' : '', flag(attribute(place, 'flipV')) ? 'down' : '']
      .filter(Boolean)
      .join(' '),
    'none',
  )

function box(noted: Noted, place: string, one: PlainElement | undefined): void {
  if (one === undefined) return
  noted.say(place + ' x', points(attribute(child(one, 'off'), 'x')))
  noted.say(place + ' y', points(attribute(child(one, 'off'), 'y')))
  noted.say(place + ' wide', points(attribute(child(one, 'ext'), 'cx')))
  noted.say(place + ' tall', points(attribute(child(one, 'ext'), 'cy')))
  noted.say(place + ' turned', (numberOf(attribute(one, 'rot')) ?? 0) / 60_000)
  noted.say(place + ' flipped', flips(one))
}
function lettering(noted: Noted, place: string, body: PlainElement | undefined): void {
  if (body === undefined) return
  noted.say(place + ' words', spoken(body))
  const settings = child(body, 'bodyPr')
  noted.say(
    place + ' fits by',
    elements(settings)
      .map((one) => local(one.name))
      .find((one) => /Autofit$|AutoFit$/.test(one)) ?? 'inherited',
  )
  noted.say(place + ' text scale', numberOf(attribute(child(settings, 'normAutofit'), 'fontScale')))
  for (const [n, one] of children(body, 'p').entries()) {
    const its = place + ' paragraph ' + (n + 1),
      face = child(one, 'r', 'rPr')
    noted.say(its + ' level', numberOf(attribute(child(one, 'pPr'), 'lvl')) ?? 0)
    noted.say(its + ' align', attribute(child(one, 'pPr'), 'algn'))
    const count = child(one, 'pPr', 'buAutoNum')
    noted.say(
      its + ' numbers',
      count === undefined ? undefined : attribute(count, 'type') + ' from ' + (attribute(count, 'startAt') ?? '1'),
    )
    noted.say(
      its + ' size',
      numberOf(attribute(face, 'sz')) === undefined ? undefined : Number(attribute(face, 'sz')) / 100,
    )
    noted.say(its + ' bold', attribute(face, 'b') === undefined ? undefined : flag(attribute(face, 'b')))
    noted.say(its + ' colour', colourOf(child(face, 'solidFill')))
    noted.say(its + ' font', attribute(child(face, 'latin'), 'typeface'))
  }
}
function table(noted: Noted, place: string, one: PlainElement): void {
  const rows = children(one, 'tr'),
    settings = child(one, 'tblPr')
  noted.say(place + ' rows', rows.length)
  noted.say(place + ' columns', children(child(one, 'tblGrid'), 'gridCol').length)
  noted.say(place + ' heading row', flag(attribute(settings, 'firstRow')))
  noted.say(place + ' bands', flag(attribute(settings, 'bandRow')))
  noted.say(place + ' style', textOr(words(child(settings, 'tableStyleId')), undefined))
  for (const [n, column] of children(child(one, 'tblGrid'), 'gridCol').entries())
    noted.say(place + ' column ' + (n + 1) + ' width', points(attribute(column, 'w')))
  for (const [r, row] of rows.entries()) {
    noted.say(place + ' row ' + (r + 1) + ' height', points(attribute(row, 'h')))
    for (const [c, cell] of children(row, 'tc').entries()) {
      const its = place + ' ' + String.fromCharCode(65 + c) + (r + 1)
      noted.say(its + ' words', spoken(child(cell, 'txBody')))
      noted.say(its + ' spans', numberOf(attribute(cell, 'gridSpan')) ?? 1)
      noted.say(its + ' spans down', numberOf(attribute(cell, 'rowSpan')) ?? 1)
      noted.say(its + ' covered', flag(attribute(cell, 'hMerge')) || flag(attribute(cell, 'vMerge')))
      noted.say(its + ' fill', colourOf(child(cell, 'tcPr', 'solidFill')))
    }
  }
}
const drawnIn = (one: PlainElement): readonly PlainElement[] => {
  const newer = children(child(one, 'Choice'), 'graphicFrame')
  return local(one.name) === 'AlternateContent' && newer.length > 0 ? newer : [one]
}
class Slide {
  #charts = 0
  readonly #file: Package
  readonly #path: string
  readonly #name: string
  constructor(file: Package, path: string, name: string) {
    this.#file = file
    this.#path = path
    this.#name = name
  }
  shapes(noted: Noted, parent: PlainElement | undefined, inside: string): readonly string[] {
    const names: string[] = []
    for (const one of elements(parent).flatMap(drawnIn)) {
      const kind = local(one.name)
      if (!['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp'].includes(kind)) continue
      const known = child(
          elements(one).find((its) => /^nv.*Pr$/.test(local(its.name))),
          'cNvPr',
        ),
        name = attribute(known, 'name') ?? '',
        place = inside + '/' + name,
        look = child(one, 'spPr') ?? child(one, 'grpSpPr')
      names.push(name)
      noted.say(place + ' is', kind)
      noted.say(place + ' description', attribute(known, 'descr'))
      box(noted, place, child(look, 'xfrm') ?? child(one, 'xfrm'))
      noted.say(
        place + ' shape',
        attribute(child(look, 'prstGeom'), 'prst') ?? (child(look, 'custGeom') === undefined ? undefined : 'custom'),
      )
      noted.say(
        place + ' handles',
        textOr(
          children(child(look, 'prstGeom', 'avLst'), 'gd')
            .map((its) => attribute(its, 'name') + '=' + attribute(its, 'fmla'))
            .join('; '),
          undefined,
        ),
      )
      noted.say(
        place + ' fill',
        colourOf(child(look, 'solidFill')) ??
          (child(look, 'noFill') ? 'none' : child(look, 'gradFill') ? 'gradient' : undefined),
      )
      noted.say(
        place + ' line',
        colourOf(child(look, 'ln', 'solidFill')) ?? (child(look, 'ln', 'noFill') ? 'none' : undefined),
      )
      noted.say(place + ' line width', points(attribute(child(look, 'ln'), 'w')))
      noted.say(place + ' shadow', child(look, 'effectLst', 'outerShdw') !== undefined)
      noted.say(
        place + ' ratio kept',
        every(one, 'spLocks')
          .concat(every(one, 'picLocks'))
          .some((its) => flag(attribute(its, 'noChangeAspect'))),
      )
      const ends = child(one, 'nvCxnSpPr', 'cNvCxnSpPr')
      noted.say(
        place + ' joined',
        kind === 'cxnSp' ? child(ends, 'stCxn') !== undefined && child(ends, 'endCxn') !== undefined : undefined,
      )
      if (kind === 'grpSp') noted.say(place + ' holds', this.shapes(noted, one, place).join(' | '))
      lettering(noted, place, child(one, 'txBody'))
      for (const its of every(kind === 'graphicFrame' ? one : undefined, 'tbl')) table(noted, place, its)
      if (kind === 'graphicFrame') diagramFacts(noted, place, this.#file, this.#path, one)
      for (const its of every(kind === 'graphicFrame' ? one : undefined, 'chart')) {
        const target = this.#file.target(this.#path, attribute(its, 'id'))
        if (target !== undefined) chartFacts(noted, this.#file, target, this.#name + ' chart ' + ++this.#charts)
      }
    }
    return names
  }
}
export function deckFacts(bytes: Uint8Array): Facts {
  const file = new Package(bytes),
    noted = new Noted(),
    main = file.main(),
    deck = file.xml(main),
    slides = children(child(deck, 'sldIdLst'), 'sldId')
  noted.say('slides', slides.length)
  noted.say('first slide number', numberOf(attribute(deck, 'firstSlideNum')) ?? 1)
  noted.say('width', points(attribute(child(deck, 'sldSz'), 'cx')))
  noted.say('height', points(attribute(child(deck, 'sldSz'), 'cy')))
  for (const [n, one] of slides.entries()) {
    const name = 'Slide ' + (n + 1),
      path = file.links(main).find((link) => [...one.attributes.values()].includes(link.id))?.target
    if (path === undefined) continue
    const root = file.xml(path)
    noted.say(name + ' hidden', attribute(root, 'show') === '0')
    noted.say(
      name + ' order',
      new Slide(file, path, name).shapes(noted, child(root, 'cSld', 'spTree'), name).join(' | '),
    )
    transitionFacts(noted, name, root)
    buildFacts(noted, name, root)
    const layout = file.linked(path, 'slideLayout')[0]
    noted.say(name + ' layout', layout === undefined ? undefined : attribute(child(file.xml(layout), 'cSld'), 'name'))
    noted.say(name + ' background', colourOf(child(root, 'cSld', 'bg', 'bgPr', 'solidFill')))
    for (const notes of file.linked(path, 'notesSlide')) {
      const body = every(file.xml(notes), 'sp').find((its) => attribute(every(its, 'ph')[0], 'type') === 'body')
      noted.say(name + ' notes', spoken(child(body, 'txBody')))
    }
  }
  return noted.facts
}
