import { Schema } from 'effect'
import { UserText, type Context } from '@office/core'
import { at, child, element, withChildren, isElement, type Element } from '@office/ooxml'
import { addingPart, type DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { defaultTheme } from './default-theme.ts'
import { toUnits } from './ids.ts'
import { placeholderType } from './inherit.ts'
import { namespaces } from './names.ts'
import { areNamed, isNotesBody, notesShape, paragraphChanges, withNoteIds } from './note-paragraphs.ts'
import { emptyGroup } from './new-slide.ts'
import { order } from './order.data.ts'
import { keptXml, treePart } from './parts.ts'
import { replaced } from './pieces.ts'
import { referenceTo, relationTypes, targetIn } from './relations.ts'
import { placeholderOf } from './shapes.ts'
import { mapTree, shapeElements, treeRoot } from './shape-tree.ts'
import { newName } from './targets.ts'
import { bodyText, emptyBody, plainText, replaceWhole } from './text-body.ts'

const kinds = 'application/vnd.openxmlformats-officedocument.'
export function notesOf(deck: Pick<DeckReader, 'related' | 'tree'>, slidePath: string): string {
  const path = deck.related(slidePath, 'notesSlide')
  return path === undefined ? '' : bodyText(child(notesShape(deck.tree(path)), 'p:txBody'))
}
const relation = (id: string, type: string, target: string) =>
  ({ id, type, target, external: false, referenced: false }) as const
export const masterBox = (
  number: number,
  name: string,
  type: string,
  idx: number | undefined,
  place: readonly [number, number, number, number] | undefined,
  text: readonly Element[] | undefined,
): Element =>
  element('p:sp', {}, [
    element('p:nvSpPr', {}, [
      element('p:cNvPr', { id: number, name }),
      element('p:cNvSpPr', {}, [
        element('a:spLocks', { noGrp: '1', ...(type === 'sldImg' ? { noRot: '1', noChangeAspect: '1' } : {}) }),
      ]),
      element('p:nvPr', {}, [element('p:ph', { type, idx })]),
    ]),
    element(
      'p:spPr',
      {},
      place === undefined
        ? []
        : [
            element('a:xfrm', {}, [
              element('a:off', { x: toUnits(place[0]), y: toUnits(place[1]) }),
              element('a:ext', { cx: toUnits(place[2]), cy: toUnits(place[3]) }),
            ]),
            element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')]),
          ],
    ),
    text === undefined ? undefined : element('p:txBody', {}, [element('a:bodyPr'), element('a:lstStyle'), ...text]),
  ])
const roots = { 'xmlns:a': namespaces.a, 'xmlns:r': namespaces.r, 'xmlns:p': namespaces.p } as const

export function newMaster(
  deck: DeckReader,
  context: Pick<Context, 'ids'>,
  kind: 'notes' | 'handout' = 'notes',
  fill: (tree: Element) => Element = (tree) => tree,
): { readonly path: string; readonly changes: readonly DeckChange[] } {
  const id = newName(context),
    path = `ppt/${kind}Masters/${kind}-${id}.xml`,
    themePath = `ppt/theme/theme-${id}.xml`
  const main = deck.tree(deck.main)
  if (main === undefined) throw new Error('This deck has no main part')
  const level = (n: number): Element =>
    element(
      `a:lvl${n}pPr`,
      {
        marL: (n - 1) * 457_200,
        algn: 'l',
        defTabSz: 914_400,
        rtl: '0',
        eaLnBrk: '1',
        latinLnBrk: '0',
        hangingPunct: '1',
      },
      [
        element('a:defRPr', { sz: 1200, kern: 1200 }, [
          element('a:solidFill', {}, [element('a:schemeClr', { val: 'tx1' })]),
          element('a:latin', { typeface: '+mn-lt' }),
          element('a:ea', { typeface: '+mn-ea' }),
          element('a:cs', { typeface: '+mn-cs' }),
        ]),
      ],
    )
  const tree = element(`p:${kind}Master`, roots, [
    element('p:cSld', {}, [
      element('p:bg', {}, [element('p:bgRef', { idx: 1001 }, [element('a:schemeClr', { val: 'bg1' })])]),
      element('p:spTree', {}, [
        ...emptyGroup(),
        ...(kind === 'notes'
          ? [
              masterBox(2, 'Slide Image Placeholder 1', 'sldImg', 2, [27, 90, 486, 273], undefined),
              masterBox(
                3,
                'Notes Placeholder 2',
                'body',
                3,
                [54, 390, 432, 300],
                [
                  element('a:p', {}, [
                    element('a:r', {}, [
                      element('a:rPr', { lang: 'en-US' }),
                      element('a:t', {}, ['Click to edit Master text styles']),
                    ]),
                  ]),
                ],
              ),
            ]
          : []),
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
    kind === 'notes' ? element('p:notesStyle', {}, [1, 2, 3, 4, 5, 6, 7, 8, 9].map(level)) : undefined,
  ])
  return {
    path,
    changes: [
      addingPart(themePath, treePart(`${kinds}theme+xml`, defaultTheme())),
      addingPart(
        path,
        treePart(`${kinds}presentationml.${kind}Master+xml`, fill(tree), [
          relation('rId1', relationTypes.theme, themePath),
        ]),
      ),
      {
        kind: 'presentationPiece',
        piece: `p:${kind}MasterIdLst`,
        xml: keptXml(
          element(`p:${kind}MasterIdLst`, {}, [
            element(`p:${kind}MasterId`, {
              'r:id': referenceTo(kind === 'notes' ? relationTypes.notesMaster : relationTypes.handoutMaster, path),
            }),
          ]),
        ),
      },
    ],
  }
}
const changeBody = (tree: Element, change: (body: Element) => Element): Element =>
  mapTree(tree, (root) =>
    withChildren(
      root,
      root.children.map((c) =>
        isElement(c) && isNotesBody(c)
          ? replaced(c, ['p:txBody'], [change(child(c, 'p:txBody') ?? emptyBody('p:txBody'))], order.shape)
          : c,
      ),
    ),
  )
export const withNotesText = (tree: Element, said: string | Element): Element =>
  withNoteIds(changeBody(tree, (body) => (typeof said === 'string' ? replaceWhole(body, plainText(said)) : said)))

export function notesChanges(
  deck: DeckReader,
  slidePath: string,
  said: string | ((body: Element) => Element),
  context: Pick<Context, 'ids'>,
): readonly DeckChange[] {
  const change = typeof said === 'string' ? (body: Element): Element => replaceWhole(body, plainText(said)) : said
  const path = deck.related(slidePath, 'notesSlide'),
    tree = path === undefined ? undefined : deck.tree(path),
    shape = notesShape(tree)
  if (path === undefined || tree === undefined)
    return newNotes(deck, slidePath, freeRelation(deck, slidePath), change(emptyBody('p:txBody')), context)
  const body = child(shape, 'p:txBody')
  if (body !== undefined && areNamed(body))
    return paragraphChanges(Schema.decodeUnknownSync(UserText)(path), body, change(body), context)
  const number =
    1 +
    Math.max(
      1,
      ...shapeElements(treeRoot(tree)).map((s) => Number(at(s, 'p:nvSpPr', 'p:cNvPr')?.attributes['id'] ?? 1)),
    )
  const here =
    shape !== undefined
      ? tree
      : mapTree(tree, (root) =>
          withChildren(root, [
            ...root.children.filter((c) => !isElement(c) || c.name !== 'p:extLst'),
            masterBox(number, `Notes Placeholder ${number - 1}`, 'body', 1, [54, 390, 432, 300], [element('a:p')]),
            ...root.children.filter((c) => isElement(c) && c.name === 'p:extLst'),
          ]),
        )
  return [
    {
      kind: 'partXml',
      path: Schema.decodeUnknownSync(UserText)(path),
      xml: keptXml(withNoteIds(changeBody(here, change))),
    },
  ]
}
export const notesBody = (deck: Pick<DeckReader, 'related' | 'tree'>, slidePath: string): Element | undefined => {
  const path = deck.related(slidePath, 'notesSlide')
  return path === undefined ? undefined : child(notesShape(deck.tree(path)), 'p:txBody')
}
export function newNotes(
  deck: DeckReader,
  slidePath: string,
  relationId: string,
  said: string | Element,
  context: Pick<Context, 'ids'>,
): readonly DeckChange[] {
  const known =
    deck.related(deck.main, 'notesMaster') ??
    targetIn(at(deck.tree(deck.main), 'p:notesMasterIdLst', 'p:notesMasterId'))
  const master = known === undefined ? newMaster(deck, context) : { path: known, changes: [] },
    next = `ppt/notesSlides/notes-${newName(context)}.xml`
  const imageIdx = known === undefined ? 2 : phIndex(deck.tree(known), 'sldImg'),
    bodyIdx = known === undefined ? 3 : phIndex(deck.tree(known), 'body')
  const sheet = element('p:notes', roots, [
    element('p:cSld', {}, [
      element('p:spTree', {}, [
        ...emptyGroup(),
        masterBox(2, 'Slide Image Placeholder 1', 'sldImg', imageIdx, undefined, undefined),
        masterBox(3, 'Notes Placeholder 2', 'body', bodyIdx, undefined, [element('a:p')]),
      ]),
    ]),
    element('p:clrMapOvr', {}, [element('a:masterClrMapping')]),
  ])
  return [
    ...master.changes,
    addingPart(
      next,
      treePart(`${kinds}presentationml.notesSlide+xml`, withNotesText(sheet, said), [
        relation('rId1', relationTypes.notesMaster, master.path),
        relation('rId2', relationTypes.slide, slidePath),
      ]),
    ),
    {
      kind: 'relate',
      path: Schema.decodeUnknownSync(UserText)(slidePath),
      relation: Schema.decodeUnknownSync(UserText)(relationId),
      type: Schema.decodeUnknownSync(UserText)(relationTypes.notes),
      target: Schema.decodeUnknownSync(UserText)(next),
    },
  ]
}
function phIndex(tree: Element | undefined, type: string): number | undefined {
  const ph = shapeElements(treeRoot(tree))
      .map(placeholderOf)
      .find((p) => p !== undefined && placeholderType(p) === type),
    index = Number(ph?.attributes['idx'])
  return Number.isFinite(index) ? index : undefined
}
export function freeRelation(deck: Pick<DeckReader, 'part'>, path: string): string {
  const used = new Set(deck.part(path)?.relations.map((r) => r.id) ?? [])
  for (let n = 1; ; n++) if (!used.has(`rIdNotes${n}`)) return `rIdNotes${n}`
}
