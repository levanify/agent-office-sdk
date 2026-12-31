import { Result } from 'effect'
import {
  readAs,
  atLeast,
  placeFrom,
  refuse,
  type EditPrincipal,
  type ProposedChange,
  type Refusal,
  type Touch,
} from '@office/core'
import { boxIn } from '../model/boxes.ts'
import { placeOfArea } from '../model/place.ts'
import { RangeChange } from '../model/range-policy.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { Steps } from './step.ts'

const denied = () => refuse('not_allowed', 'A workbook range rule prevents this change')
function manage(
  change: Extract<ProposedChange, { readonly kind: 'edit' }>,
  principal: EditPrincipal | undefined,
): Refusal | undefined {
  if (
    principal?.role !== 'owner' ||
    principal.via !== 'person' ||
    principal.review === true ||
    !principal.member(principal.person)
  )
    return refuse('not_allowed', 'Only a workbook owner acting in person can change range rules')
  if (change.edit === 'rangePolicy') {
    const policy = readAs(RangeChange, change.recorded)
    if (Result.isFailure(policy) || policy.success.grants?.some((id) => !principal.member(id)))
      return refuse('not_allowed', 'Choose current members of this organization')
    return undefined
  }
  const steps = readAs(Steps, change.recorded)
  if (
    Result.isFailure(steps) ||
    steps.success.steps.some(
      (step) => step.do !== 'rangePolicies' || step.to.some((rule) => rule.grants.some((id) => !principal.member(id))),
    )
  )
    return denied()
  return undefined
}

function destination(touch: Touch) {
  if ('opens' in touch) return touch.opens
  if ('writes' in touch) return placeFrom(touch.writes.replace(/\/(numbers|note|edges)$/u, ''))
  if ('joins' in touch) return touch.joins
  return undefined
}
export function authorizeRanges(
  book: WorkbookReader,
  change: ProposedChange,
  principal: EditPrincipal | undefined,
): Refusal | undefined {
  if (
    change.kind === 'edit' &&
    (change.edit === 'rangePolicy' ||
      (change.edit === 'putBack' && change.touches.some((t) => 'writes' in t && t.writes.endsWith('/rangePolicies'))))
  )
    return manage(change, principal)
  for (const sheet of book.sheets) {
    const rules = sheet.parts.rangePolicies
    if (rules === undefined || rules.length === 0) continue
    if (principal === undefined || !principal.member(principal.person)) return denied()
    if (
      change.kind === 'edit' &&
      change.edit === 'copySheet' &&
      change.touches.some((t) => 'uses' in t && t.uses === placeFrom(sheet.id) && t.what === 'content')
    )
      return denied()
    for (const rule of rules) {
      const box = boxIn(sheet, rule.area)
      if (box === undefined || box.fromRow > box.toRow || box.fromColumn > box.toColumn) return denied()
      const protectedPlace = placeOfArea(sheet.id, rule.area)
      for (const touch of change.touches) {
        const place = destination(touch)
        if (place === undefined || !book.overlaps(place, protectedPlace)) continue
        if ('writes' in touch && touch.what === 'existence')
          return refuse('not_allowed', 'Remove the range rule before deleting or moving protected cells')
        if (!atLeast(principal.role, 'editor') || !rule.grants.includes(principal.person)) return denied()
      }
    }
  }
  return undefined
}
