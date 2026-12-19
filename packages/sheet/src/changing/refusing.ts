import { refuse, type Refusal } from '@office/core'
import type { WhyNot } from './writing.ts'

export const saysNo = <R extends string>(why: WhyNot<R> | undefined): Refusal<R> | undefined => (why === undefined ? undefined : refuse(why.reason, why.message, undefined, why.old))
export const firstNo = <R extends string>(...reasons: readonly (WhyNot<R> | undefined)[]): Refusal<R> | undefined => saysNo(reasons.find((why) => why !== undefined))
export const missing = (what: string): Refusal<'deleted'> => refuse('deleted', `${what} is not there any more. Read the file again`)
