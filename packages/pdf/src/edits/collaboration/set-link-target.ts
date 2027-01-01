import { defineEdit, refuse, undoWith, type Edit } from '@office/core'
import { check, resolve, Retarget, SetLinkTarget, touches, type LinkState } from '../../model/links.ts'
import { firstPage, setLinkTarget as pageLink } from '../links/set-link-target.ts'

export const linkExample = Object.freeze({ revision: 0, ...firstPage })
export const setLinkTarget: Edit<LinkState, LinkState, 'setLinkTarget', typeof SetLinkTarget.Type, Retarget> =
  defineEdit<LinkState, LinkState>()({
    name: 'setLinkTarget',
    role: pageLink.role,
    version: pageLink.version,
    says: pageLink.says,
    input: SetLinkTarget,
    stored: Retarget,
    refuses: ['invalid', 'deleted', 'changed_since'],
    resolve: ({ destinations }, { revision, id, target }, context) => {
      if (destinations === undefined) {
        context.leaveToServer?.()
        return refuse('invalid', 'Use the original PDF to change links')
      }
      if (revision !== context.baseRevision) return refuse('changed_since', 'Use the revision of the PDF you read')
      return resolve(destinations, { id, target })
    },
    check: ({ destinations }, change) => {
      if (destinations === undefined) return refuse('invalid', 'This PDF link cannot be changed')
      return (
        check(destinations, change) ??
        (destinations.supports(change) ? undefined : refuse('invalid', 'This PDF cannot save the new destination'))
      )
    },
    touches,
    apply: ({ destinations }, change) => {
      destinations?.apply(change)
      return undoWith(setLinkTarget, { id: change.id, before: change.after, after: change.before })
    },
    example: linkExample,
  })
