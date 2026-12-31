import { named, taking, defineEdit, isRefusal, refuse, type Touch } from '@office/core'
import { elementsOf } from '@office/ooxml'
import { Schema } from 'effect'
import { checkFields, placed } from '../../model/block-steps.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { copied, kept } from '../../model/fragment-copy.ts'
import { aboutFragment, fragmentPart, fragmentsIn } from '../../model/fragments.ts'
import { PartPath } from '../../model/ids.ts'
import { Making } from '../../model/making.ts'
import { tableDepth } from '../../model/nested-tables.ts'
import { withValues } from '../../model/placeholders.ts'
import { keyOf } from '../../model/steps.ts'
import { touchesOf } from '../../model/step-touches.ts'
import { At, blocksAt, seatAt, Where } from '../../model/targets.ts'
import { sameTree } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

const most = 200
export const buildingBlock = defineEdit<DocReader, Doc>()({
  ...asSteps,
  touches: (doc, edit) => [
    ...touchesOf(doc, edit),
    ...(edit.copies ?? []).map((id): Touch => ({ uses: doc.placeOf(id), what: 'content' })),
  ],
  check: (doc, edit) => {
    if (edit.copies?.some((id) => doc.find(id) === undefined) === true)
      return refuse('deleted', 'A block of that fragment is no longer in the document')
    for (const step of edit.steps) {
      if (step.kind !== 'slot' || step.shared === undefined || step.xml === null) continue
      const next = doc.treeOf({ xml: step.xml }),
        tree = doc.tree(step.path)
      if (next.name !== 'w:docPart') continue
      const now = tree === undefined ? undefined : elementsOf(tree).find((e) => keyOf(e) === step.key)
      if (now === undefined) return refuse('deleted', 'That fragment is no longer in the library')
      if (!sameTree(now, next))
        return refuse('changed_since', 'That fragment has changed since. Read the library again')
    }
    return asSteps.check(doc, edit)
  },
  name: 'buildingBlock',
  says: 'Save blocks by name, or insert a copy at where with {{key}} parameters. Inspect @fragments.',
  input: taking({
    library: Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(60), Schema.isPattern(/^[\p{L}\p{N} _.-]+$/u)),
    blocks: Schema.optional(Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(100))),
    where: Schema.optional(Where),
    parameters: Schema.optional(
      named(
        Schema.String.check(Schema.isPattern(/^[A-Za-z][A-Za-z0-9_]{0,39}$/)),
        Schema.String.check(Schema.isMaxLength(2000)),
      ),
    ),
    replace: Schema.optional(Schema.Literal(true)),
    remove: Schema.optional(Schema.Literal(true)),
  }),
  resolve: (doc, { library: name, blocks, where, parameters, replace, remove }, context) => {
    if (
      [blocks, where, remove].filter((x) => x !== undefined).length !== 1 ||
      (parameters !== undefined && where === undefined) ||
      (replace !== undefined && blocks === undefined)
    )
      return refuse('invalid', 'Send blocks to save, where to insert, or remove. Send only one of them')
    const making = new Making(doc, context),
      all = fragmentsIn(doc),
      there = all.find((f) => f.name === name),
      path = doc.related('glossary')
    if (blocks !== undefined) {
      if (there !== undefined && replace === undefined)
        return refuse('invalid', `There is a fragment "${name}". Send "replace": true to change it`)
      if (there === undefined && all.length >= most)
        return refuse('invalid', `A library holds up to ${most} fragments. Remove one first`)
      if (path !== undefined && doc.tree(path) === undefined)
        return refuse('invalid', 'Import this document again to add fragments beside its older building blocks')
      const chosen = blocksAt(doc, blocks)
      if (isRefusal(chosen)) return chosen
      if (chosen.some((b) => doc.storyOf(b.id)?.path !== doc.main))
        return refuse('invalid', 'Choose blocks in the document body')
      const cut = checkFields(doc, chosen)
      if (cut !== undefined) return cut
      const body = kept(
        making,
        making.library(),
        chosen.map((b) => b.element),
      )
      if (isRefusal(body)) return body
      making.slot('glossary', fragmentPart(name, body))
      const saved = making.steps([])
      return isRefusal(saved) ? saved : { ...saved, copies: chosen.map((b) => b.id) }
    }
    if (there === undefined || path === undefined) {
      const known = all.map((f) => f.name).slice(0, 40)
      return refuse(
        'invalid',
        `There is no fragment "${name}". ${known.length === 0 ? 'The library is empty' : `There are: ${known.join(', ')}`}`,
      )
    }
    const key = keyOf(there.part)
    if (where === undefined)
      return making.steps([{ kind: 'slot', path: Schema.decodeUnknownSync(PartPath)(path), key, xml: null }])
    const wanted = aboutFragment(there).fragment.parameters,
      given = parameters ?? {},
      missing = wanted.filter((k) => !Object.hasOwn(given, k)),
      unknown = Object.keys(given).filter((k) => !wanted.includes(k))
    if (missing.length > 0) return refuse('invalid', `Supply the parameters ${missing.join(', ')}`)
    if (unknown.length > 0) return refuse('invalid', `"${name}" has no parameters ${unknown.join(', ')}`)
    const seat = seatAt(doc, where)
    if (isRefusal(seat)) return seat
    if (doc.storyOf(seat.inside)?.path !== doc.main) return refuse('invalid', 'Choose a place in the document body')
    const deep = there.blocks.some((b) => b.name === 'w:tbl') ? tableDepth(doc, seat, there.blocks) : undefined
    if (deep !== undefined) return deep
    const body = copied(making, path, withValues(there.blocks, given))
    if (isRefusal(body)) return body
    making.needs('glossary', there.part)
    return making.steps(placed(doc, seat, body, making.block))
  },
  example: { library: 'Greeting', blocks: ['paragraph 1'] },
})
