import { Schema } from 'effect'

export const savedJson = Schema.decodeUnknownResult(Schema.fromJsonString(Schema.Unknown))
