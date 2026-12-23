import { respond, restrictedForm } from '../../model/word-forms.ts'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { At, paragraphAt } from '../../model/targets.ts'
import { OptionKey, option, withChoice } from '../../model/word-choices.ts'
import { asSteps } from '../undo/put-back.ts'

export const control = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'control',
  input: z.strictObject({
    at: At,
    options: z.array(option).min(2).max(32).optional(),
    selected: OptionKey.nullable(),
    status: z.boolean().optional(),
  }),
  says: 'Set a Word choice or status on a paragraph. Supply options to define values and labels. Select by value, or null to keep only its text.',
  refuses: ['invalid', 'deleted', 'changed_since', 'not_allowed', 'unsupported'],
  resolve: (doc, args, context) => {
    const at = paragraphAt(doc, args.at)
    if (isRefusal(at)) return at
    if (at.spot.drawing !== undefined || doc.blockAt(at.id) === undefined || doc.storyOf(at.id)?.path !== doc.main)
      return refuse('invalid', 'Select a paragraph in the main text')
    const making = new Making(doc, context)
    const form = restrictedForm(doc)
    if (form) {
      if (args.options !== undefined || args.status !== undefined || args.selected === null)
        return refuse('not_allowed', 'Choose a listed value without changing the form')
      return respond(making, form, at.id, args.selected)
    }
    const changed = withChoice(at.element, 'choice' + at.id, args)
    if (isRefusal(changed)) return changed
    making.change(at.id, () => changed)
    return making.steps([])
  },
  example: {
    at: 'paragraph 1',
    options: [
      { value: 'new', label: 'New' },
      { value: 'done', label: 'Done' },
    ],
    selected: 'new',
    status: true,
  },
})
