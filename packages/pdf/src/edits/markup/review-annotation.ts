import { defineEdit, undoWith, type Edit } from '@office/core'
import {
  ReviewAnnotation,
  ReviewChange,
  checkReview,
  resolveReview,
  reviewTouches,
  type ReviewState,
} from '../../model/annotation-review.ts'
export const reviewAnnotation: Edit<ReviewState, ReviewState, 'reviewAnnotation', ReviewAnnotation, ReviewChange> =
  defineEdit<ReviewState, ReviewState>()({
    name: 'reviewAnnotation',
    role: 'editor',
    version: 1,
    says: 'Change the review state of a PDF annotation and keep its history',
    input: ReviewAnnotation,
    stored: ReviewChange,
    refuses: ['invalid', 'deleted', 'changed_since', 'unsupported'],
    resolve: resolveReview,
    check: (state, change) => checkReview(state, change, true),
    touches: reviewTouches,
    apply: ({ review }, change) => {
      review?.apply(change)
      return undoWith(reviewAnnotation, { ...change, adding: !change.adding })
    },
    example: { revision: 1, annotation: 'a_1', state: 'resolved', reply: 'Checked the amount' },
  })
