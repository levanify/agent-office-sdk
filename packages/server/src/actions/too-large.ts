import { refuse, type Refusal, type Role } from '@office/core'
import { needs } from '../access/roles.ts'

export const tooLargeToWrite = (title: string): Refusal =>
  refuse(
    'too_large',
    `"${title}" is too large for a new copy on this server. If it was uploaded, somebody who may edit it can still download it as it was uploaded. For a new copy, split it into smaller files`,
  )
export const whyNotShown = (role: Role | undefined, refusal: Refusal): Refusal =>
  refusal.refused === 'too_large' && needs(role, 'editor') !== undefined
    ? refuse(
        'too_large',
        'This file is too large to be shown on this server to somebody who may not edit it. Somebody with the role editor can read more of it, and download it as it was uploaded',
      )
    : refusal
export const tooLargeForNewReaders = (title: string): Refusal =>
  refuse(
    'too_large',
    `"${title}" in this workspace is too large for this server to check what new people would see in it, so nobody new can be let in here. Make another workspace for them`,
  )
