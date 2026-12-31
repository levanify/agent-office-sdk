import { Schema } from 'effect'
import { taking, defineEdit, refuse, UserText } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { newMaster } from '../../model/notes.ts'
import { keptXml } from '../../model/parts.ts'
import { filledMaster, handoutSlots, masterPath, printMaster } from '../../model/print-master.ts'
import { handoutChanges, slidesOnHandout } from '../../model/slide-show.ts'
import { changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const line = Schema.optional(Schema.String.check(Schema.isMaxLength(70), Schema.isPattern(/^[^\r\n]*$/)))
export const setPrintMaster = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setPrintMaster',
  role: 'editor',
  refuses: ['invalid', 'deleted'],
  says: 'Repeat header/footer or set handout grid. See Notes Master or Handout Master. Blank clears.',
  input: taking({
    kind: Schema.Literals(['notes', 'handout']),
    header: line,
    footer: line,
    slots: Schema.optional(handoutSlots),
  }),
  resolve: (deck, { kind, slots, header, footer }, context) => {
    if (kind === 'notes' && slots !== undefined) return refuse('invalid', 'Only handouts have multiple slides per page')
    if (header === undefined && footer === undefined && slots === undefined)
      return refuse('invalid', 'Supply a header, footer or grid')
    const before = printMaster(deck, kind),
      path = masterPath(deck, kind)
    const fields = {
      header: header ?? before.header,
      footer: footer ?? before.footer,
    }
    const stored = slidesOnHandout(deck),
      moved = stored === undefined && before.slots !== 4 ? before.slots : undefined,
      wanted = slots ?? moved,
      grid = wanted === undefined || wanted === stored ? [] : handoutChanges(deck, wanted, context)
    if (path === undefined)
      return changes(deck, [...newMaster(deck, context, kind, (tree) => filledMaster(tree, fields)).changes, ...grid])
    const tree = deck.tree(path)
    if (tree === undefined) return refuse('invalid', 'The print master part is missing')
    return changes(deck, [
      { kind: 'partXml', path: Schema.decodeUnknownSync(UserText)(path), xml: keptXml(filledMaster(tree, fields)) },
      ...grid,
    ])
  },
  example: { kind: 'handout', header: 'Team meeting', slots: 4 },
})
