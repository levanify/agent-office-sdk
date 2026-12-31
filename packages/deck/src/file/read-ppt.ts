import { Schema } from 'effect'
import { Amount, UserText } from '@office/core'
import { element, mapElements, withAttributes, withChildren, type Element } from '@office/ooxml'
import { applyChanges, type DeckChange } from '../model/changes.ts'
import type { Deck } from '../model/deck.ts'
import { SlideId } from '../model/ids.ts'
import { namespaces } from '../model/names.ts'
import { emptyGroup } from '../model/new-slide.ts'
import { newNotes } from '../model/notes.ts'
import { bytesPart, treePart } from '../model/parts.ts'
import { referenceTo, relationTypes } from '../model/relations.ts'
import type { SlideEntry } from '../model/slides.ts'
import { emptyDeck } from './empty-deck.ts'
import { readDeck, type OpenedDeck } from './read-deck.ts'
import { pageSize } from './template.data.ts'
import { writeDeck } from './write-deck.ts'
import { damaged, Room } from './ppt-records.ts'
import { fillOf, OldInk, themeColours } from './ppt-ink.ts'
import { oldPresentation, type OldMaster, type OldPresentation, type OldSlide } from './ppt-presentation.ts'
import type { OldProperties } from './ppt-properties.ts'
import type { OldPicture } from './ppt-pictures.ts'
import type { OldShape } from './ppt-shapes.ts'
import type { OldLevel } from './ppt-styles.ts'
import { ShapeWriter, type Holder, type SheetSetting } from './ppt-shape-xml.ts'
import { unit } from './ppt-text-xml.ts'

const kinds = 'application/vnd.openxmlformats-officedocument.presentationml.',
  main = 'ppt/presentation.xml',
  masterPath = 'ppt/slideMasters/slideMaster1.xml',
  themePath = 'ppt/theme/theme1.xml',
  firstLayout = 101
const roots = { 'xmlns:a': namespaces.a, 'xmlns:r': namespaces.r, 'xmlns:p': namespaces.p } as const
const styleAbove: ReadonlyMap<number, readonly number[]> = new Map([
  [5, [5, 1]],
  [6, [6, 0]],
  [7, [7, 1]],
  [8, [8, 1]],
])
const holders: ReadonlyMap<number, Holder> = new Map<number, Holder>([
  [0x01, { type: 'title', text: 0 }],
  [0x02, { type: 'body', idx: 1, text: 1 }],
  [0x03, { type: 'ctrTitle', text: 6 }],
  [0x04, { type: 'subTitle', idx: 1, text: 5 }],
  [0x07, { type: 'dt', idx: 10, text: 4 }],
  [0x08, { type: 'sldNum', idx: 12, text: 4 }],
  [0x09, { type: 'ftr', idx: 11, text: 4 }],
])
const titles: readonly number[] = [0x0d, 0x0f, 0x11],
  bodies: readonly number[] = [0x0e, 0x10, 0x12, 0x13, 0x19],
  feet: readonly number[] = [0x07, 0x08, 0x09]
const flat = (shapes: readonly OldShape[]): readonly OldShape[] => shapes.flatMap((s) => [s, ...flat(s.members)])
const pictureTypes = {
  png: 'image/png',
  jpeg: 'image/jpeg',
  bmp: 'image/bmp',
  tiff: 'image/tiff',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
} as const
const layoutPath = (index: number): string => `ppt/slideLayouts/slideLayout${firstLayout + index}.xml`

class OldDeckWriter {
  readonly #old: OldPresentation
  readonly #deck: Deck
  readonly #theme: readonly string[]
  readonly #notes = new Set<string>()
  readonly #pictures = new Map<OldPicture, string>()
  readonly #masterShapes = new Map<OldMaster, ReadonlyMap<number, OldShape>>()
  readonly #room = new Room()
  readonly #layouts = new Map<number, { readonly path: string; readonly holders: ReadonlyMap<string, Holder> }>()
  #names = 0
  constructor(old: OldPresentation, title: string) {
    this.#old = old
    this.#deck = emptyDeck(title)
    this.#theme = themeColours([...old.masters.values()].find((m) => m.colours !== undefined)?.colours)
  }
  readonly #picture = (index: number): string | undefined => {
    const picture = this.#old.pictures.at(index)
    if (picture === undefined) return undefined
    const known = this.#pictures.get(picture)
    if (known !== undefined) return known
    const path = `ppt/media/old-${index}.${picture.ending}`,
      relation = referenceTo(relationTypes.image, path)
    this.#deck.putPart(path, bytesPart(pictureTypes[picture.ending], picture.bytes))
    this.#pictures.set(picture, relation)
    return relation
  }
  readonly #link = (number: number): string | undefined => {
    const target = this.#old.links.get(number)
    if (target !== undefined && /^(https?|mailto):/i.test(target))
      return referenceTo(relationTypes.hyperlink, target.replace(/[\0-\x20]/g, ''), true)
    this.#notes.add('Links to slides, files and programs of this file were left out')
    return undefined
  }
  #levels(master: OldMaster | undefined, type: number): readonly OldLevel[] {
    if (type === 4) return this.#old.otherText
    const seen = new Set<OldMaster>()
    for (let one = master; one !== undefined && !seen.has(one); one = this.#old.masters.get(one.above)) {
      seen.add(one)
      for (const kind of styleAbove.get(type) ?? [type]) {
        const own = one.styles.get(kind)
        if (own !== undefined && own.length > 0) return own
      }
    }
    return this.#old.otherText
  }
  #shapesOf(master: OldMaster | undefined): ReadonlyMap<number, OldShape> | undefined {
    if (master === undefined) return undefined
    const known = this.#masterShapes.get(master)
    if (known !== undefined) return known
    const shapes = new Map(flat(master.drawing.shapes).map((s) => [s.number, s]))
    this.#masterShapes.set(master, shapes)
    return shapes
  }
  #setting(
    master: OldMaster | undefined,
    ink: OldInk,
    more: Pick<SheetSetting, 'holderOf' | 'forLayout' | 'foot'>,
  ): SheetSetting {
    const shapes = this.#shapesOf(master)
    return {
      ink,
      ...more,
      fonts: this.#old.fonts,
      levelsFor: (type) => this.#levels(master, type),
      masterShape: (number) => (number === undefined ? undefined : shapes?.get(number)),
      picture: this.#picture,
      link: this.#link,
      note: (text) => {
        this.#notes.add(text)
      },
      take: this.#room.take,
    }
  }
  #background(own: OldProperties | undefined, ink: OldInk): Element | undefined {
    if (own === undefined) return undefined
    const fill = fillOf({
      all: [own],
      ink,
      usual: true,
      picture: (index, name) => {
        const relation = this.#picture(index)
        return relation === undefined
          ? undefined
          : element(name, {}, [
              element('a:blip', { 'r:embed': relation }),
              element('a:stretch', {}, [element('a:fillRect')]),
            ])
      },
    })
    return fill === undefined || fill.name === 'a:noFill'
      ? undefined
      : element('p:bg', {}, [element('p:bgPr', {}, [fill, element('a:effectLst')])])
  }
  #layout(master: OldMaster, index: number): void {
    const ink = new OldInk(master.colours, this.#theme),
      used = new Map<string, Holder>()
    const holderOf = (shape: OldShape): Holder | undefined => {
      const holder = shape.placeholder === undefined ? undefined : holders.get(shape.placeholder)
      if (holder === undefined || used.has(familyOf(holder))) return undefined
      used.set(familyOf(holder), holder)
      return holder
    }
    const writer = new ShapeWriter(this.#setting(master, ink, { holderOf, forLayout: true, foot: { footer: ' ' } })),
      shapes = master.drawing.shapes.flatMap(writer.write),
      background =
        this.#background(master.drawing.background, ink) ??
        this.#background({ numbers: new Map([[0x181, 0x08000000]]), texts: new Map(), lists: new Map() }, ink)
    const path = layoutPath(index)
    this.#deck.putPart(
      path,
      treePart(
        `${kinds}slideLayout+xml`,
        element('p:sldLayout', { ...roots, preserve: '1', userDrawn: '1', showMasterSp: '0' }, [
          element('p:cSld', { name: `Imported master ${index + 1}` }, [
            background,
            element('p:spTree', {}, [...emptyGroup(), ...shapes]),
          ]),
          element('p:clrMapOvr', {}, [element('a:masterClrMapping')]),
        ]),
        [{ id: 'rId1', type: relationTypes.master, target: masterPath, external: false, referenced: false }],
      ),
    )
    this.#layouts.set(master.number, { path, holders: used })
  }
  #slide(slide: OldSlide, index: number): SlideEntry {
    const master = this.#old.masters.get(slide.master),
      layout = this.#layouts.get(slide.master),
      colours = slide.follows.colours ? master?.colours : (slide.colours ?? master?.colours),
      ink = new OldInk(colours, this.#theme),
      used = new Set<string>()
    const holderOf = (shape: OldShape): Holder | undefined => {
      const { placeholder } = shape
      if (placeholder === undefined) return undefined
      const family = titles.includes(placeholder)
          ? 'title'
          : bodies.includes(placeholder)
            ? 'body'
            : feet.includes(placeholder)
              ? familyOf(holders.get(placeholder))
              : undefined,
        holder = family === undefined ? undefined : layout?.holders.get(family)
      if (family === undefined || holder === undefined || used.has(family)) return undefined
      used.add(family)
      return holder
    }
    const { foot } = slide,
      writer = new ShapeWriter(
        this.#setting(master, ink, {
          holderOf,
          forLayout: false,
          foot: { footer: foot?.footerText, date: foot?.dateText },
        }),
      )
    const own = slide.drawing.shapes,
      there = new Set(own.map((s) => s.placeholder)),
      wanted = [
        ...(foot?.date === true ? [0x07] : []),
        ...(foot?.number === true ? [0x08] : []),
        ...(foot?.footer === true ? [0x09] : []),
      ],
      below = wanted.flatMap((foot) =>
        there.has(foot) ? [] : (master?.drawing.shapes.find((s) => s.placeholder === foot) ?? []),
      )
    const shapes = [...own, ...below].flatMap(writer.write),
      sameInk = slide.follows.colours || colours?.join() === master?.colours?.join(),
      from = slide.follows.background ? (sameInk ? undefined : master?.drawing.background) : slide.drawing.background,
      path = `ppt/slides/slide${index + 1}.xml`
    this.#deck.putPart(
      path,
      treePart(
        `${kinds}slide+xml`,
        element(
          'p:sld',
          { ...roots, show: slide.hidden ? '0' : undefined, showMasterSp: slide.follows.shapes ? undefined : '0' },
          [
            element('p:cSld', {}, [this.#background(from, ink), element('p:spTree', {}, [...emptyGroup(), ...shapes])]),
            element('p:clrMapOvr', {}, [element('a:masterClrMapping')]),
            slide.advanceMs === undefined
              ? undefined
              : element('p:transition', { advTm: Math.max(0, Math.min(86_400_000, slide.advanceMs)) }),
          ],
        ),
        [
          {
            id: 'rId1',
            type: relationTypes.layout,
            target: layout?.path ?? 'ppt/slideLayouts/slideLayout2.xml',
            external: false,
            referenced: false,
          },
        ],
      ),
    )
    return {
      id: Schema.decodeUnknownSync(SlideId)(`p_o${index + 1}`),
      path: Schema.decodeUnknownSync(UserText)(path),
      number: Schema.decodeUnknownSync(Amount)(256 + index),
    }
  }
  #settings(): void {
    const { width, height, firstNumber } = this.#old,
      size = { cx: Math.round(width * unit), cy: Math.round(height * unit) },
      across = width / 8 / pageSize.width,
      down = height / 8 / pageSize.height
    const scaled = (tree: Element): Element =>
      mapElements(tree, (e) => {
        if (e.name === 'a:off')
          return withAttributes(e, {
            x: Math.round(Number(e.attributes['x']) * across),
            y: Math.round(Number(e.attributes['y']) * down),
          })
        return e.name === 'a:ext' && e.attributes['cx'] !== undefined
          ? withAttributes(e, {
              cx: Math.round(Number(e.attributes['cx']) * across),
              cy: Math.round(Number(e.attributes['cy']) * down),
            })
          : e
      })
    for (const path of this.#deck.paths) {
      const tree = /^ppt\/slide(Layouts|Masters)\//.test(path) ? this.#deck.tree(path) : undefined
      if (tree !== undefined) this.#deck.putTree(path, scaled(tree))
    }
    const presentation = this.#deck.tree(main),
      theme = this.#deck.tree(themePath)
    if (presentation === undefined || theme === undefined) throw new Error('The empty deck has no presentation')
    this.#deck.putTree(
      main,
      withAttributes(
        mapElements(presentation, (e) => (e.name === 'p:sldSz' ? withAttributes(e, size) : e)),
        { firstSlideNum: firstNumber === 1 ? undefined : firstNumber },
      ),
    )
    const named = new Map(
      ['a:lt1', 'a:dk1', 'a:lt2', 'a:dk2', 'a:accent1', 'a:accent2', 'a:hlink', 'a:folHlink'].map((name, i) => [
        name,
        this.#theme[i] ?? '000000',
      ]),
    )
    this.#deck.putTree(
      themePath,
      mapElements(theme, (e) => {
        const hex = named.get(e.name)
        return hex === undefined ? e : withChildren(e, [element('a:srgbClr', { val: hex })])
      }),
    )
  }
  #listLayouts(): void {
    const master = this.#deck.tree(masterPath)
    if (master === undefined) throw new Error('The empty deck has no master')
    this.#deck.putTree(
      masterPath,
      mapElements(master, (e) =>
        e.name === 'p:sldLayoutIdLst'
          ? withChildren(e, [
              ...e.children,
              ...[...this.#layouts.values()].map(({ path }, i) =>
                element('p:sldLayoutId', { id: 2_147_484_000 + i, 'r:id': referenceTo(relationTypes.layout, path) }),
              ),
            ])
          : e,
      ),
    )
  }
  write(): OpenedDeck {
    const { slides, masters, has } = this.#old
    this.#settings()
    ;[...masters.values()].forEach((master, i) => {
      this.#layout(master, i)
    })
    this.#listLayouts()
    this.#deck.putSlides(slides.map((slide, i) => this.#slide(slide, i)))
    const ids = { next: (): string => `old${++this.#names}` }
    slides.forEach((slide, i) => {
      const path = this.#deck.slides[i]?.path
      if (slide.notes === '' || path === undefined) return
      const changes: readonly DeckChange[] = newNotes(this.#deck, path, 'rIdNotes1', slide.notes, { ids })
      applyChanges(this.#deck, { changes })
    })
    if (has.motion) this.#notes.add('Animations and transitions of this file were left out')
    if (has.media) this.#notes.add('Sounds and films of this file were left out')
    if (has.macros) this.#notes.add('Macros of this file were left out')
    if (has.comments) this.#notes.add('Comments of this file were left out')
    const { deck, notes } = readDeck(writeDeck(this.#deck).bytes, this.#deck.title)
    return {
      deck,
      notes: ['This PowerPoint 97–2003 file was turned into a new deck. Download it as PPTX', ...this.#notes, ...notes],
    }
  }
}
const familyOf = (holder: Holder | undefined): string =>
  holder === undefined
    ? ''
    : /title$/i.test(holder.type) && holder.type !== 'subTitle'
      ? 'title'
      : holder.type === 'body' || holder.type === 'subTitle'
        ? 'body'
        : holder.type

export function readPpt(streams: ReadonlyMap<string, Uint8Array>, title: string): OpenedDeck {
  try {
    return new OldDeckWriter(oldPresentation(streams), title).write()
  } catch (problem) {
    if (problem instanceof RangeError) throw damaged('A record ends too early')
    throw problem
  }
}
