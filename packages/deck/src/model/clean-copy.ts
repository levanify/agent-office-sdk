import { mayOpen, ShownPictures, type PictureCutter } from '@office/draw'
import {
  child,
  element,
  elementsOf,
  everyElement,
  isElement,
  withAttributes,
  withChildren,
  type Element,
  type Node,
} from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import { layoutsOf } from './inherit.ts'
import { asPicture, pictureOfOldObject } from './old-object.ts'
import { putPiece, putSlidePiece } from './pieces.ts'
import { treeOf, treePart, withTree, type Part } from './parts.ts'
import { ownId } from './names.ts'
import { kindOfRelation, readReference, referenceTo, relationTypes, type PartRelation } from './relations.ts'
import { aboutShape, isShape, shownChoice } from './shape-tree.ts'
import { withoutUnseen } from './shown-shapes.ts'
import { targetsOf } from './main-part.ts'
import { hasWords, onlyWordsOf, withoutUnseenWords, wordsOfItems } from './unseen-words.ts'
import { formOf } from './deck-forms.ts'
import { timedPiece, timingOf } from './transition.ts'
import { allowedInDecks } from './presentation-names.ts'

const allowed =
  /^image\/|\.presentationml\.(presentation|slide|slideLayout|slideMaster|slideshow|template|tableStyles)(\.main)?\+xml$|\.drawingml\.(chart|diagram\w+)\+xml$|\.theme(Override)?\+xml$|ms-office\.(chartex|chartstyle|chartcolorstyle|drawingml\.diagramDrawing)\+xml$|ms-powerpoint\.(presentation|slideshow|template)\.macroEnabled\.main\+xml$/
const designKinds: ReadonlySet<string> = new Set(['slideLayout', 'slideMaster']),
  withShapes: ReadonlySet<string> = new Set(['p:sld', 'p:sldLayout', 'p:sldMaster'])
const oldObjects: ReadonlySet<string> = new Set(['p:oleObj', 'p:control']),
  diagramData = 'drawingml.diagramData+xml'
const isPicture = (type: string): boolean => type.startsWith('image/')
const isTree = (part: Part): boolean => part.type.endsWith('xml') && part.type !== 'image/svg+xml'

function shownObject(e: Element, deck: DeckReader, path: string): Element {
  for (const inside of everyElement(e))
    if (oldObjects.has(inside.name)) {
      const picture = elementsOf(inside).find((c) => c.name === 'p:pic')
      if (picture !== undefined) return picture
    }
  const old = pictureOfOldObject(e, deck, path)
  return old === undefined ? e : asPicture(e, old)
}
function standIn(object: Element, shown: Element): Element {
  const about = aboutShape(object),
    transform = child(object, 'p:xfrm'),
    named = withChildren(
      shown,
      shown.children.map((c) =>
        !isElement(c) || !c.name.startsWith('p:nv') || about === undefined
          ? c
          : withChildren(
              c,
              c.children.map((d) => (isElement(d) && d.name === 'p:cNvPr' ? about : d)),
            ),
      ),
    )
  const placed =
    transform === undefined || shown.name === 'p:graphicFrame'
      ? named
      : putPiece(named, 'position', element('piece', {}, [transform]))
  return withAttributes(placed, { [ownId]: object.attributes[ownId] })
}
function drawnOfTwo(e: Element): Element {
  const shown = shownChoice(e),
    choice =
      shown === undefined ? undefined : elementsOf(e).find((c) => c.name === 'mc:Choice' && c.children.includes(shown))
  if (shown === undefined) return e
  if (choice === undefined) return standIn(e, shown)
  const fallback = [...everyElement(shown)].some((x) => x.name === 'm:t') ? child(e, 'mc:Fallback') : undefined
  return withChildren(e, [
    withChildren(choice, [shown]),
    ...(fallback === undefined ? [] : [onlyWordsOf(fallback, shown)]),
  ])
}
const isEmptyExtension = (e: Element): boolean =>
  e.name.endsWith(':ext') && e.attributes['uri'] !== undefined && elementsOf(e).length === 0
const isEmptyFormula = (e: Element): boolean =>
  (e.name === 'm:oMath' && elementsOf(e).length === 0) ||
  (e.name === 'm:oMathPara' && child(e, 'm:oMath') === undefined) ||
  (e.name === 'a14:m' && elementsOf(e).length === 0)
const isUnknownChoice = (e: Element): boolean => e.name === 'mc:Choice' && (e.attributes['Requires'] ?? '') === ''
function pruned(e: Element): Element {
  const children = e.children.flatMap((c): readonly Node[] => {
    if (!isElement(c)) return [c]
    const next = pruned(c),
      empty = elementsOf(next).length === 0
    return isEmptyExtension(next) ||
      isUnknownChoice(next) ||
      isEmptyFormula(next) ||
      (empty && (next.name.endsWith(':extLst') || next.name === 'mc:AlternateContent'))
      ? []
      : [next]
  })
  return children.length === e.children.length && children.every((c, i) => c === e.children[i])
    ? e
    : withChildren(e, children)
}
const hasTarget = (e: Element): boolean =>
  [...everyElement(e)].some((x) =>
    Object.entries(x.attributes).some(([name, value]) => name.startsWith('r:') && readReference(value) !== undefined),
  )
const numbersOf = (tree: Element): ReadonlySet<string> =>
  new Set([...everyElement(tree)].flatMap((e) => (e.name.endsWith(':cNvPr') ? [e.attributes['id'] ?? ''] : [])))
const modelOf = (data: Element): Element | undefined =>
  [...everyElement(data)].find((e) => e.name === 'dsp:dataModelExt')

export class CleanCopy {
  readonly #deck: DeckReader
  readonly #pictures: ShownPictures
  readonly #names = allowedInDecks()
  readonly #designs: ReadonlySet<string>
  readonly #undrawn = new Set<string>()
  constructor(deck: DeckReader, cut?: PictureCutter) {
    this.#deck = deck
    this.#pictures = new ShownPictures('ppt/media', cut)
    const used = deck.slides.flatMap((s) => deck.related(s.path, 'slideLayout') ?? []),
      layouts =
        used.length > 0
          ? used
          : layoutsOf(deck)
              .slice(0, 1)
              .map((l) => l.path)
    this.#designs = new Set([...layouts, ...layouts.flatMap((path) => deck.related(path, 'slideMaster') ?? [])])
  }
  readonly has = (design: string): boolean => this.#designs.has(design)
  get pictures(): ShownPictures['made'] {
    return this.#pictures.made
  }
  readonly isUndrawnDiagram = (path: string): boolean => this.#undrawn.has(path)
  readonly #mayGo = (path: string, type: string): boolean =>
    designKinds.has(kindOfRelation(type)) ? this.#designs.has(path) : allowed.test(this.#deck.part(path)?.type ?? '')
  readonly #bytes = (value: string): Uint8Array | undefined => {
    const r = readReference(value),
      its = r === undefined || r.external ? undefined : this.#deck.part(r.target)?.content
    return its?.kind === 'bytes' ? its.bytes : undefined
  }

  tree(whole: Element, path: string): Element | undefined {
    return this.#finished(this.#drawn(whole, path))
  }
  part(part: Part, path: string): Part | undefined {
    if (!allowed.test(part.type)) return undefined
    const type = formOf(part.type)?.plain ?? part.type
    if (!isTree(part)) return { ...part, type, relations: [] }
    const shown = this.#finished(
      this.#pictures.shown(this.#drawn(treeOf(part), path), this.#bytes, (to) => referenceTo(relationTypes.image, to)),
    )
    if (shown === undefined) return undefined
    const next = withTree(part, shown),
      relations = next.relations.filter(
        (r) =>
          r.referenced ||
          (!r.external &&
            kindOfRelation(r.type) !== 'slide' &&
            !isPicture(this.#deck.part(r.target)?.type ?? '') &&
            this.#mayGo(r.target, r.type)),
      )
    return {
      ...next,
      type,
      relations,
      content: next.content.kind === 'tree' ? { ...next.content, original: undefined } : next.content,
    }
  }

  #drawn(whole: Element, path: string): Element {
    if (this.#deck.part(path)?.type.endsWith(diagramData) === true) return this.#diagram(whole, path)
    const tree = withShapes.has(whole.name)
      ? withoutUnseenWords(withoutUnseen(whole, this.#deck.size), this.#deck, path)
      : whole
    return this.#resolved(tree.name === 'p:sld' ? putSlidePiece(tree, 'name', element('piece')) : tree, path)[0] ?? tree
  }
  #diagram(data: Element, path: string): Element {
    const wanted = modelOf(data)?.attributes['relId']
    let around: string | undefined
    for (const slide of this.#deck.paths) {
      const part = this.#deck.part(slide)
      if (part === undefined || !targetsOf(part).includes(path)) continue
      around ??= slide
      const drawings = part.relations.filter((r) => kindOfRelation(r.type) === 'diagramDrawing'),
        found = drawings.find((r) => r.id === wanted) ?? (drawings.length === 1 ? drawings[0] : undefined),
        drawn = found === undefined ? undefined : this.#deck.tree(found.target)
      if (drawn !== undefined && hasWords(drawn)) return onlyWordsOf(data, drawn)
    }
    const kept = wordsOfItems(data, this.#deck, around)
    if (hasWords(kept)) this.#undrawn.add(path)
    return kept
  }
  #resolved(e: Element, path: string): readonly Element[] {
    if (e.name === 'mc:AlternateContent' && elementsOf(e).some((c) => elementsOf(c).some(isShape))) {
      const drawn = drawnOfTwo(e)
      if (drawn !== e && drawn.name !== e.name) return this.#resolved(drawn, path)
      return [
        withChildren(
          e,
          elementsOf(drawn).map((c) =>
            withChildren(
              c,
              elementsOf(c).flatMap((x) => this.#resolved(x, path)),
            ),
          ),
        ),
      ]
    }
    const object = e.name === 'p:graphicFrame' ? shownObject(e, this.#deck, path) : e
    if (object !== e) return this.#resolved(standIn(e, object), path)
    const bad = Object.entries(e.attributes)
      .filter(([name, value]) => name.startsWith('r:') && !this.#leadsOn(value))
      .map(([name]) => name)
    if (bad.length > 0 && e.name !== 'a:blip') return []
    const own = bad.length === 0 ? e : withAttributes(e, Object.fromEntries(bad.map((name) => [name, undefined])))
    const children = own.children.flatMap((c): readonly Node[] => (isElement(c) ? this.#resolved(c, path) : [c]))
    return [
      children.length === own.children.length && children.every((c, i) => c === own.children[i])
        ? own
        : withChildren(own, children),
    ]
  }
  #leadsOn(value: string): boolean {
    const r = readReference(value)
    return (
      r === undefined ||
      (r.external ? kindOfRelation(r.type) === 'hyperlink' && mayOpen(r.target) : this.#mayGo(r.target, r.type))
    )
  }
  #finished(drawn: Element): Element | undefined {
    const clean = this.#names.clean(
        withChildren(
          drawn,
          drawn.children.filter((c) => !isElement(c) || c.name !== 'p:timing' || this.#staysWhole(c, drawn)),
        ),
      ),
      tree = clean === undefined ? undefined : pruned(clean),
      model = drawn.name === 'dgm:dataModel' ? modelOf(drawn)?.attributes['relId'] : undefined
    if (tree !== undefined && drawn.name === 'p:sld' && timingOf(drawn).transition === 'morph') {
      return putSlidePiece(tree, 'transition', timedPiece(tree, undefined, 'morph', undefined))
    }
    if (tree === undefined || model === undefined || !/^\w{1,40}$/.test(model)) return tree
    const inside = element('dsp:dataModelExt', {
      'xmlns:dsp': 'http://schemas.microsoft.com/office/drawing/2008/diagram',
      relId: model,
      minVer: 'http://schemas.openxmlformats.org/drawingml/2006/diagram',
    })
    return withChildren(tree, [
      ...tree.children,
      element('dgm:extLst', {}, [
        element('a:ext', { uri: 'http://schemas.microsoft.com/office/drawing/2008/diagram' }, [inside]),
      ]),
    ])
  }
  #staysWhole(timing: Element, around: Element): boolean {
    const here = numbersOf(around)
    return (
      !hasTarget(timing) &&
      this.#names.clean(timing) === timing &&
      [...everyElement(timing)].every((e) => e.attributes['spid'] === undefined || here.has(e.attributes['spid']))
    )
  }
}
export function cleanRoot(
  deck: DeckReader,
  title = deck.title,
): { readonly root: Part; readonly core: Part; readonly corePath: string } {
  const corePath = 'docProps/core.xml',
    relation = (id: string, type: string, target: string): PartRelation => ({
      id,
      type,
      target,
      external: false,
      referenced: false,
    })
  const core = treePart(
    'application/vnd.openxmlformats-package.core-properties+xml',
    element(
      'cp:coreProperties',
      {
        'xmlns:cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
        'xmlns:dc': 'http://purl.org/dc/elements/1.1/',
      },
      [element('dc:title', {}, [title])],
    ),
  )
  return {
    root: {
      type: '',
      relations: [
        relation('rId1', relationTypes.presentation, deck.main),
        relation('rId2', relationTypes.coreProperties, corePath),
      ],
      content: { kind: 'bytes', bytes: new Uint8Array() },
      loose: false,
    },
    core,
    corePath,
  }
}
