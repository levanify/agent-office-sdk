import { taking, defineEdit, isRefusal, refuse, UserText, type Context, type Refusal } from '@office/core'
import { child, element, withChild, withChildren, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import { findPlace } from '../../model/address.ts'
import { addingPart, type DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { designLayouts, placeholdersOn, type DesignLayout } from '../../model/design-layouts.ts'
import { DesignId, designTree, PlaceholderEdit } from '../../model/design-placeholders.ts'
import { isFoot, placeholderType } from '../../model/inherit.ts'
import { isLocked } from '../../model/locks.ts'
import { ontoLayout } from '../../model/new-slide.ts'
import { order } from '../../model/order.data.ts'
import { copyOfPart, keptXml, withTree } from '../../model/parts.ts'
import { kindOfRelation, referenceTo, relationTypes } from '../../model/relations.ts'
import { shapeChanges } from '../../model/shape-changes.ts'
import { numberFor } from '../../model/shape-tree.ts'
import { placeholderOf } from '../../model/shapes.ts'
import { At, changes, newName } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const input = taking({
  action: Schema.Literals(['createMaster', 'createLayout', 'editMaster', 'editLayout', 'bind']),
  layout: Schema.Union([DesignId, Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(500))]),
  name: Schema.optional(Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(100))),
  slide: Schema.optional(At),
  placeholders: Schema.optional(Schema.Array(PlaceholderEdit).check(Schema.isMinLength(1), Schema.isMaxLength(100))),
})
type Input = typeof input.Type
type Plan = readonly DeckChange[] | Refusal<'invalid' | 'deleted' | 'unsupported' | 'not_allowed'>

function bind(deck: DeckReader, layout: DesignLayout, request: Input, context: Context): Plan {
  const where = request.slide === undefined ? undefined : findPlace(deck, request.slide)
  if (request.name !== undefined || where === undefined || where.shape !== undefined || where.notes === true)
    return refuse('invalid', 'Choose a slide and a layout to bind')
  const { slide } = where
  const tree = deck.tree(slide.path),
    after = deck.tree(layout.path)
  const relation = deck.part(slide.path)?.relations.find((r) => kindOfRelation(r.type) === 'slideLayout')
  if (!tree || !after || !relation) return refuse('deleted', 'The slide or layout is missing')
  const assigned = new Map<string, Element>(),
    targets = placeholdersOn(after)
  const used = new Set<number>()
  for (const edit of request.placeholders ?? []) {
    if (!('shape' in edit)) return refuse('invalid', 'Bind a slide shape to a placeholder ID')
    const place = findPlace(deck, edit.shape),
      shape = place?.shape
    const ph = shape === undefined ? undefined : placeholderOf(shape.element)
    const matches = targets.filter((item) => item.id === edit.id),
      target = matches[0]
    if (
      !target ||
      matches.length !== 1 ||
      isFoot(target.type) ||
      !shape ||
      !ph ||
      place.slide.id !== slide.id ||
      shape.groups.length > 0 ||
      isFoot(placeholderType(ph)) ||
      assigned.has(shape.id) ||
      used.has(edit.id)
    )
      return refuse('invalid', 'Assign one slide placeholder to each layout slot')
    if (isLocked(shape.element, 'noMove') || isLocked(shape.element, 'noResize'))
      return refuse('not_allowed', 'That placeholder is locked')
    assigned.set(shape.id, target.shape)
    used.add(edit.id)
  }
  const laid = ontoLayout(tree, deck.tree(relation.target), after, context, assigned)
  return [
    {
      kind: 'relate',
      path: slide.path,
      relation: Schema.decodeUnknownSync(UserText)(relation.id),
      type: Schema.decodeUnknownSync(UserText)(relationTypes.layout),
      target: Schema.decodeUnknownSync(UserText)(layout.path),
    },
    ...shapeChanges(slide.id, tree, laid),
  ]
}

function clone(
  deck: DeckReader,
  layout: DesignLayout,
  all: readonly DesignLayout[],
  request: Input,
  edited: Element,
  context: Context,
): Plan {
  const layoutPart = deck.part(layout.path),
    masterPart = deck.part(layout.master),
    masterTree = deck.tree(layout.master)
  const name = request.name
  if (name === undefined) return refuse('invalid', 'Name the new layout')
  if (!layoutPart || !masterPart || !masterTree) return refuse('deleted', 'The source layout or master is missing')
  const newMaster = request.action === 'createMaster'
  const key = newName(context)
  const path = 'ppt/slideLayouts/layout-' + key + '.xml',
    master = newMaster ? 'ppt/slideMasters/master-' + key + '.xml' : layout.master
  const taken = new Set(all.flatMap((item) => [item.id, item.masterId]))
  const free = (seed: string) => {
    let value = 2147483648 + numberFor(seed, undefined)
    while (taken.has(value)) value = value === 4294967295 ? 2147483648 : value + 1
    taken.add(value)
    return value
  }
  const slot = element('p:sldLayoutId', { id: free(path), 'r:id': referenceTo(relationTypes.layout, path) })
  const next = copyOfPart(withTree(layoutPart, edited), new Map([[layout.master, master]]))
  const layoutChange = addingPart(path, next)
  if (!newMaster) {
    const list = child(masterTree, 'p:sldLayoutIdLst') ?? element('p:sldLayoutIdLst')
    const updated = withChild(masterTree, withChildren(list, [...list.children, slot]), order.master)
    return [layoutChange, { kind: 'partXml', path: Schema.decodeUnknownSync(UserText)(master), xml: keptXml(updated) }]
  }
  const theme = deck.related(layout.master, 'theme')
  const list = child(deck.tree(deck.main), 'p:sldMasterIdLst')
  if (theme === undefined || !list) return refuse('unsupported', 'The master has no theme or presentation entry')
  const copiedTheme = 'ppt/theme/theme-' + key + '.xml'
  const titled = designTree(masterTree, name, [], context)
  if (isRefusal(titled)) return titled
  const tree = withChild(titled, element('p:sldLayoutIdLst', {}, [slot]), order.master)
  const copied = copyOfPart(withTree(masterPart, tree), new Map([[theme, copiedTheme]]))
  const entry = element('p:sldMasterId', { id: free(master), 'r:id': referenceTo(relationTypes.master, master) })
  return [
    {
      kind: 'copyPart',
      from: Schema.decodeUnknownSync(UserText)(theme),
      path: Schema.decodeUnknownSync(UserText)(copiedTheme),
      renamed: [],
    },
    addingPart(master, copied),
    layoutChange,
    {
      kind: 'presentationPiece',
      piece: 'p:sldMasterIdLst',
      xml: keptXml(withChildren(list, [...list.children, entry])),
    },
  ]
}

export const setDesignLayout = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setDesignLayout',
  role: 'editor',
  refuses: ['invalid', 'deleted', 'not_allowed', 'unsupported'],
  says: 'See Slide designs for IDs. Derive masters or layouts, size boxes in points or bind placeholders. Keep overrides.',
  input,
  resolve: (deck, request, context) => {
    const { action, layout, name, placeholders = [], slide } = request
    const all = designLayouts(deck)
    const matches = all.filter((item) =>
      typeof layout === 'number' ? item.id === layout : item.name.toLowerCase() === layout.toLowerCase(),
    )
    const target = matches[0]
    if (matches.length !== 1 || !target) return refuse('invalid', 'Choose one layout by name or native layout ID')
    if (action === 'bind') {
      const plan = bind(deck, target, request, context)
      return isRefusal(plan) ? plan : changes(deck, plan)
    }
    if (slide !== undefined || (name === undefined && placeholders.length === 0))
      return refuse('invalid', 'Specify a name or a change to the placeholders')
    const create = action === 'createLayout' || action === 'createMaster',
      master = action === 'editMaster'
    if (
      name !== undefined &&
      all.some(
        (item) =>
          (master ? item.masterName : item.name).toLowerCase() === name.toLowerCase() &&
          (create || (master ? item.master !== target.master : item.path !== target.path)),
      )
    )
      return refuse('invalid', 'Choose an unused design name')
    const path = master ? target.master : target.path,
      tree = deck.tree(path)
    if (!tree) return refuse('deleted', 'The design is missing')
    const next = designTree(tree, name, placeholders, context)
    if (isRefusal(next)) return next
    if (!create)
      return changes(deck, [{ kind: 'partXml', path: Schema.decodeUnknownSync(UserText)(path), xml: keptXml(next) }])
    const plan = clone(deck, target, all, request, next, context)
    return isRefusal(plan) ? plan : changes(deck, plan)
  },
  example: {
    action: 'createLayout',
    layout: 'Title Only',
    name: 'Brief',
    placeholders: [{ add: 'body', position: { x: 60, y: 140, width: 500, height: 220 } }],
  },
})
