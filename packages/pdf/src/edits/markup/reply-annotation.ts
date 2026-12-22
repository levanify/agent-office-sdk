import { defineEdit, undoWith, type Edit } from '@office/core'
import {
  ReplyAnnotation,
  ReviewChange,
  checkReview,
  resolveReview,
  reviewTouches,
  type ReviewState,
} from '../../model/annotation-review.ts'
export const replyAnnotation: Edit<ReviewState, ReviewState, 'replyAnnotation', ReplyAnnotation, ReviewChange> =
  defineEdit<ReviewState, ReviewState>()({
    name: 'replyAnnotation',
    role: 'commenter',
    version: 1,
    says: 'Reply to a PDF annotation without changing its review state',
    input: ReplyAnnotation,
    stored: ReviewChange,
    refuses: ['invalid', 'deleted', 'changed_since', 'unsupported'],
    resolve: resolveReview,
    check: (state, change) => checkReview(state, change, false),
    touches: reviewTouches,
    apply: ({ review }, change) => {
      review?.apply(change)
      return undoWith(replyAnnotation, { ...change, adding: !change.adding })
    },
    example: { revision: 1, annotation: 'a_1', reply: 'Please check this amount' },
  })
