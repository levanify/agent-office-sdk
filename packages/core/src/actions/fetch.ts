import { cellFind, filterView, duplicateKeys, splitFields } from '../define/sheet-requests.ts'
import { z } from 'zod'
import { reads, taking } from '../define/action.ts'
import { basis, id, page, version } from '../define/fields.ts'
import { fetchReply, parts } from '../define/fetch-reply.ts'

export const fetch = reads({
  role: 'viewer',
  does: 'Read a file, part of one, or a folder',
  order: 'as it stands in the file',
  roles: {
    olderVersion: 'editor',
    outline: 'viewer',
    content: 'viewer',
    object: 'viewer',
    picture: 'viewer',
    view: 'viewer',
    comments: 'commenter',
    history: 'editor',
    comparison: 'editor',
    trace: 'viewer',
    dependents: 'viewer',
    edits: 'viewer',
    capabilities: 'viewer',
    presentation: 'editor',
    checks: 'viewer',
    macros: 'editor',
    addIns: 'viewer',
    items: 'viewer',
    draft: 'editor',
    approval: 'viewer',
  },
  input: taking({
    id: id.describe(
      'An ID we gave you, or the address of a file, review or approval. For capabilities before creation use spreadsheet, document or deck',
    ),
    what: z
      .enum(parts)
      .default('outline')
      .describe(
        'object reads cells or text with IDs. capabilities lists registered operations and permissions. Supply one operation ID in place for its input schema. dependents lists the files whose linked numbers are not what this file says now. For a workbook, checks looks for balance sheets that do not balance, cash that does not tie, wrong signs, typed numbers in formulas and uneven rows. macros lists its macros, and shows the code of the module named in place. addIns lists formulas of Bloomberg, Capital IQ, FactSet and other add-ins with their inputs. view is for our own display inside a chat. Read content or picture instead',
      ),
    place: z
      .string()
      .max(2_000)
      .optional()
      .describe(
        'Such as Revenue!A1:F20, or an ID from the outline. For a deck object use Slide sections, Slide numbers, Slide designs, Background of Slide 1, Theme of Slide 1, Text fit of Slide 1/Title 1 or Text format of Slide 1/Title 1. Substitute addresses from the outline. For edits, the names of the edits you want in full. For spreadsheet history, name one cell at revision to follow its values and authors after since through sorts and moves. Keep following next even on empty pages',
      ),
    places: z
      .array(z.string().max(2_000))
      .min(1)
      .max(8)
      .optional()
      .describe('For picture: several slides, pages or ranges at once, instead of "place"'),
    filterView: filterView
      .optional()
      .describe(
        'Private spreadsheet object read. Select a table or range with headings. Returns only matching visible row IDs and addresses. Does not change other readers or the workbook.',
      ),
    duplicates: duplicateKeys
      .optional()
      .describe(
        'Preview deleteRows on a spreadsheet object range. Keys are column letters. Each duplicate row has its ID and address, and text gives the retained row. Defaults to a header, case-insensitive text and keeping the first row.',
      ),
    split: splitFields
      .optional()
      .describe(
        'Spreadsheet object read on a single column. Preview splitText without changing cells. Each field has its proposed text, destination and current cell. A collision needs overwrite permission.',
      ),
    find: cellFind
      .optional()
      .describe(
        'For spreadsheet object reads. Match a value, formatted text or formula in the specified range. By default match part of a cell and ignore case.',
      ),
    only: z
      .enum(['linked', 'cited', 'no_source'])
      .optional()
      .describe(
        'For trace. no_source lists only the numbers that nobody can check. Look at them before a file goes out',
      ),
    draft: id.optional(),
    revision: version.optional(),
    since: version.optional().describe('Everything after this revision'),
    comparedWith: id
      .optional()
      .describe('For comparison, another document to set beside this one. It needs the editor role on both'),
    categories: z
      .array(z.enum(['words', 'formatting', 'layout']))
      .min(1)
      .max(3)
      .optional()
      .describe('With comparedWith, only these kinds of difference'),
    ...page,
    ...basis,
  }),
  reply: fetchReply,
})
