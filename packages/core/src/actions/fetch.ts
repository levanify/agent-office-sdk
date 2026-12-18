import { z } from 'zod'
import { forms, giving, reads, taking, word } from '../define/action.ts'
import { answer, basis, cell, id, next, page, type, version } from '../define/fields.ts'

const parts = ['outline', 'content', 'picture', 'comments', 'history', 'comparison', 'trace', 'edits', 'items', 'draft', 'approval'] as const

export const fetch = reads({
  role: 'viewer',
  does: 'Read a file, part of one, or a folder',
  order: 'as it stands in the file',
  roles: { olderVersion: 'editor', outline: 'viewer', content: 'viewer', picture: 'viewer', comments: 'commenter', history: 'editor', comparison: 'editor', trace: 'viewer', edits: 'viewer', items: 'viewer', draft: 'editor', approval: 'viewer' },
  input: taking({
    id, what: z.enum(parts).default('outline'), place: z.string().max(2_000).optional().describe('Such as Revenue!A1:F20, or an ID from the outline. For edits, the names of the edits you want in full'),
    draft: id.optional(), revision: version.optional(), since: version.optional().describe('Everything after this revision'), ...page, ...basis,
  }),
  reply: giving({
    id, type, what: word(parts), title: z.string().optional(), revision: z.int(), next,
    outline: z.array(giving({ place: z.string(), title: z.string(), id: z.string().optional() })).optional(),
    cells: z.array(z.array(cell)).optional(),
    range: z.string().optional(),
    text: z.array(giving({ place: z.string(), text: z.string(), id: z.string().optional(), kind: z.string().optional() })).optional(),
    picture: z.string().optional().describe('A PNG as base64'),
    notExact: z.array(z.string()).optional().describe('What the picture could not show exactly'),
    items: z.array(giving({ id, type, title: z.string() })).optional(),
    comments: z.array(giving({ id, place: z.string(), by: z.string(), text: z.string(), open: z.boolean(), at: z.string().optional(), replyTo: z.string().optional() })).optional(),
    changes: z.array(giving({ id, revision: z.int(), by: z.string(), at: z.string(), says: z.string().optional(), via: z.string().optional(), request: z.string().optional() })).optional(),
    differences: z.array(giving({ place: z.string(), before: cell.optional(), after: cell.optional(), textBefore: z.string().optional(), textAfter: z.string().optional() })).optional(),
    sources: z.array(giving({ place: z.string(), id: id.optional(), from: z.string(), state: word(['current', 'changed', 'gone', 'not_visible_to_you', 'not_checked_yet']), depth: z.int().optional(), value: z.string().optional() })).optional(),
    edits: z.array(giving({ name: z.string(), does: z.string(), takes: z.unknown().optional().describe('What it takes, as JSON Schema'), example: z.unknown().optional() })).optional(),
    clashes: z.array(giving({ item: id, place: z.string(), why: z.string(), before: cell.optional().describe('What it was when the draft began'), main: cell.optional(), draft: cell.optional(), merged: cell.optional().describe('What it comes to after the merge, when both sides moved it'), changedBy: z.string().optional().describe('Who changed it in the file since'), changedAt: z.string().optional(), suggests: z.string().optional().describe('What an agent suggests to choose. A person decides'), suggestsWhy: z.string().optional(), suggestedBy: z.string().optional(), choices: z.array(z.string()).optional().describe('What decide takes for this item. Without it: main or draft'), choice: z.string().optional() })).optional(),
    approval: word(['waiting', 'approved', 'declined', 'expired', 'withdrawn']).optional(),
    approvalUrl: z.string().optional(),
    ...answer,
  }).meta(forms('what', { outline: ['outline'], content: ['cells|text'], picture: ['picture'], comments: ['comments'], history: ['changes'], comparison: ['differences'], trace: ['sources'], edits: ['edits'], items: ['items'], draft: ['clashes'], approval: ['approval', 'approvalUrl?'] })),
})
