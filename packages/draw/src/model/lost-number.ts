import { Schema } from 'effect'
import { UserText } from '@office/core'

export const lostNumber = Schema.decodeUnknownSync(UserText)('[number missing]')
