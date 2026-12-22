import { defineEdit, refuse, UserText } from '@office/core'
import { at, elementsOf } from '@office/ooxml'
import { z } from 'zod'
import { findPlace } from '../../model/address.ts'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { keptXml } from '../../model/parts.ts'
import { targetIn } from '../../model/relations.ts'
import { At, changes } from '../../model/targets.ts'
import { changedTheme, designPath, ThemeColors, ThemeFonts } from '../../model/theme-tokens.ts'
import { asChanges } from '../undo/put-back.ts'

export const setTheme = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setTheme',
  role: 'editor',
  refuses: ['invalid', 'deleted', 'unsupported'],
  says: 'Change theme colors and fonts for all slide masters or the shared design of one slide. Inspect Theme of Slide 1 for values and affected slides. Explicit overrides stay fixed.',
  input: z.strictObject({
    scope: z.union([z.literal('all'), z.strictObject({ slide: At })]),
    colors: ThemeColors.optional(),
    fonts: ThemeFonts.optional(),
  }),
  resolve: (deck, { scope, colors = {}, fonts = {} }) => {
    if ([...Object.values(colors), ...Object.values(fonts)].every((value) => value === undefined))
      return refuse('invalid', 'Choose at least one theme color or typeface')
    const paths = new Set<string | undefined>()
    if (scope === 'all') {
      const list = at(deck.tree(deck.main), 'p:sldMasterIdLst')
      if (list !== undefined)
        for (const entry of elementsOf(list)) {
          if (entry.name !== 'p:sldMasterId') continue
          const master = targetIn(entry)
          paths.add(master === undefined ? undefined : deck.related(master, 'theme'))
        }
    } else {
      const target = findPlace(deck, scope.slide)
      if (target === undefined || target.shape !== undefined || target.notes === true)
        return refuse('invalid', 'Name a slide to edit its shared design')
      paths.add(designPath(deck, target.slide))
    }
    if (paths.size === 0) return refuse('unsupported', 'This deck has no slide masters')
    const edits: DeckChange[] = []
    for (const path of paths) {
      if (path === undefined) return refuse('unsupported', 'A slide master has no theme')
      const tree = deck.tree(path)
      if (tree === undefined) return refuse('deleted', 'The design is missing')
      const next = changedTheme(tree, { colors, fonts })
      if (next === undefined) return refuse('unsupported', 'This theme does not define the selected colors and fonts')
      edits.push({ kind: 'partXml', path: UserText.parse(path), xml: keptXml(next) })
    }
    return changes(deck, edits)
  },
  example: { scope: { slide: 'Slide 1' }, colors: { accent1: '#135724' }, fonts: { heading: 'Georgia' } },
})
