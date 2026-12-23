import { z } from 'zod'
import { giving, word } from './action.ts'
export const picture = giving({
  type: z.enum(['image/png', 'image/jpeg', 'image/bmp', 'image/gif']),
  across: z.int().positive(),
  down: z.int().positive(),
})
  .optional()
  .describe('Original media type and pixel dimensions. Use the frame ID to move or resize.')
export const ink = giving({
  colour: z.string().regex(/^#[0-9a-fA-F]{6}$/),
  width: z.number().positive().max(1000),
  count: z.int().min(2).max(4096),
  samples: z
    .array(giving({ x: z.number().nonnegative(), y: z.number().nonnegative(), pressure: z.number().positive().max(1) }))
    .min(2)
    .max(4096)
    .optional(),
})
  .optional()
  .describe('Read this frame by ID for the original frame-local samples, indexed from zero.')
const task = giving({
  id: z.string(),
  label: z.string(),
  start: z.iso.date(),
  end: z.iso.date(),
  lane: z.int().nonnegative(),
})
const dependency = giving({ from: z.string(), to: z.string(), lag: z.int().nonnegative() })
export const frameAppearance = giving({
  calendarKind: z.enum(['records', 'standalone']).optional().describe('Read this frame by ID for its schedule.'),
  calendar: z
    .discriminatedUnion('kind', [
      giving({
        kind: z.literal('standalone'),
        tasks: z.array(task).max(500).readonly(),
        links: z.array(dependency).max(1000).readonly(),
      }),
      giving({ kind: z.literal('records'), source: z.string(), table: z.string(), start: z.string(), end: z.string() }),
    ])
    .optional()
    .describe(
      'For a Records schedule supply boardAt on its table read with columns start then end and a matching Gantt schedule. For a standalone task use setCalendar with kind resize to reflow its successors.',
    ),

  binding: giving({
    source: z.string(),
    table: z.string(),
    group: z.string(),
    order: z.string(),
    measure: z.string().nullable(),
    fields: z.array(z.string()).max(64).readonly(),
  })
    .optional()
    .describe(
      'Records link. Supply boardAt on a current object read of the table using recordGrid with these fields and kanban group and rank from order.',
    ),
  linkState: z
    .enum(['hidden', 'locked', 'visible'])
    .optional()
    .describe('Inspect the frame by ID to include ancestor visibility and locks.'),
  entity: z
    .enum(['class', 'er', 'sequence'])
    .optional()
    .describe('Participant in a class, entity relationship or sequence diagram.'),
  mindMap: giving({
    count: z.int().min(1).max(1000),
    nodes: z
      .array(
        giving({
          id: z.string(),
          parent: z.string().nullable(),
          label: z.string().max(2048),
          x: z.number(),
          y: z.number(),
        }),
      )
      .max(1000)
      .optional(),
  })
    .optional()
    .describe('Fetch this frame ID for ordered nodes and world centers. Null parent means the root frame.'),
  noteOwner: z
    .string()
    .min(1)
    .max(200)
    .optional()
    .describe('The person who claimed this sticky note. Attribution does not change access.'),
  hidden: z
    .boolean()
    .optional()
    .describe('Hide this frame and its descendants during presentation only. The editor still shows them.'),
  style: giving({
    preset: z.enum(['rect', 'diamond', 'note']),
    fill: z.string().regex(/^#[0-9a-fA-F]{6}$/),
    colour: z.string().regex(/^#[0-9a-fA-F]{6}$/),
    size: z.number().positive().max(1000),
    degrees: z.number().min(-360).max(360).optional(),
    bold: z.boolean(),
    italic: z.boolean(),
  })
    .optional()
    .describe('Face style and local clockwise rotation about the frame center'),
  local: giving({ x: z.number(), y: z.number() })
    .optional()
    .describe('Origin relative to the parent, or the world origin of a root frame'),
  paint: giving({ left: z.number(), top: z.number(), right: z.number(), bottom: z.number() })
    .nullable()
    .optional()
    .describe('Visible world bounds after ancestor clipping, or null when fully clipped'),
})
const port = giving({ id: z.string(), side: word(['left', 'right', 'top', 'bottom']) })
const point = giving({ x: z.number(), y: z.number() })
const cardinality = word(['one', 'zeroOrOne', 'oneOrMany', 'zeroOrMany'])
export const edge = giving({
  semantic: z
    .discriminatedUnion('kind', [
      giving({ kind: z.literal('association') }),
      giving({ kind: z.literal('inheritance') }),
      giving({ kind: z.literal('er'), from: cardinality, to: cardinality }),
      giving({ kind: z.literal('message'), order: z.int().min(0).max(999) }),
    ])
    .optional()
    .describe('Diagram relationship with endpoint counts for ER or zero-based order for messages.'),
  from: port,
  to: port,
  route: giving({ points: z.array(point).min(2).max(6), label: point }).optional(),
  unavailable: z.string().optional(),
})
  .optional()
  .describe(
    'Connector ports. Read the connector ID directly for the current world route and label center, or the reason no path exists.',
  )
export type EdgeReply = Readonly<NonNullable<z.infer<typeof edge>>>
