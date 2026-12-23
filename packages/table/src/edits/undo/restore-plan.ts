import { defineInverse, undoWith, type Inverse } from '@office/core'
import { applyPlan, checkPlan, planTouches, planChange, type PlanChange } from '../../model/planning.ts'
import type { Base, BaseReader } from '../../model/records.ts'
export const scheduleEdit = Object.freeze({
  version: 1,
  check: checkPlan,
  touches: planTouches,
  stored: planChange,
  refuses: ['invalid', 'deleted', 'changed_since'] as const,
  apply: (state: Base, step: PlanChange) => undoWith(restorePlan, applyPlan(state, step)),
})
export const restorePlan: Inverse<BaseReader, Base, 'restorePlan', PlanChange> = defineInverse<BaseReader, Base>()({
  ...scheduleEdit,
  name: 'restorePlan',
})
