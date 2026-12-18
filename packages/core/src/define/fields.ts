import { z } from 'zod'
import { forms, giving, taking, word } from './action.ts'

export const fileKinds = ['spreadsheet', 'deck', 'document'] as const
export const kinds = [...fileKinds, 'folder'] as const
export type FileKind = (typeof fileKinds)[number]

export const id = z.string().max(200).describe('An ID we gave you. Do not take it apart')
export const version = z.int().nonnegative()
export const callId = z.string().min(1).max(100).describe('Your own ID for this call. Sending it again does nothing twice. It begins with the generation that our replies show, such as g1-')
export const request = id.describe('Our ID of the work that this call belongs to. Every reply has it. Send it with everything you do for one request of the person')
export const seen = z.string().max(500).describe('What you have been shown up to this reply. Send it with your next call')
export const had = z.array(seen).min(1).max(1_000).describe('The "seen" of the last reply you have. Name several if you read several things at the same time')
export const page = { after: z.string().max(2_000).optional().describe('Where the last page ended'), limit: z.int().min(1).max(500).default(100) }
export const basis = { request: request.optional(), seen: had.optional() }
export const based = { request, seen: had }
export const answer = { request, seen, generation: z.string().describe('Begin your next changeId with it') }

export const type = word([...kinds, 'workspace'])
export const status = word(['done', 'waiting_for_approval'])
export const next = z.string().optional()
export const taken = { change: id.optional().describe('Our ID of this change. Give it to undo') }
export const outcome = { done: ['change'], waiting_for_approval: ['approvalUrl'] }
export const answered = giving({ status, revision: z.int().optional(), approvalUrl: z.string().optional(), ...taken, ...answer }).meta(forms('status', outcome))

export const plain = z.union([z.string(), z.number(), z.boolean(), z.null()])
export const cell = giving({
  state: word(['typed', 'calculated', 'saved', 'may_be_old', 'out_of_date', 'missing']),
  value: plain.optional(),
  shown: z.string().optional(),
  lastKnown: plain.optional(),
  asOf: z.string().optional(),
  error: z.string().optional(),
  formula: z.string().optional(),
}).meta(forms('state', { typed: ['value|error'], calculated: ['value|error'], saved: ['value|error'], may_be_old: ['lastKnown'], out_of_date: ['lastKnown'], missing: [] }))
export type CellReply = z.infer<typeof cell>

export const at = z.string().min(1).max(2_000).describe('Such as Revenue!C12, or an ID')
export const rawEdit = z.looseObject({ edit: z.string().max(60) })
export const moving = z.union([
  taking({ kind: z.literal('give'), to: z.string().max(500).describe('An email address or a person\'s ID'), role: z.enum(['viewer', 'commenter', 'editor', 'owner']) }),
  taking({ kind: z.literal('remove'), from: z.string().max(500) }),
  taking({ kind: z.literal('restrict'), on: z.boolean() }),
  taking({ kind: z.literal('move'), to: id }),
])
