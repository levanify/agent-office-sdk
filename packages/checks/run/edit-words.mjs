import { jsonSchema } from '../../core/src/public.ts'
import { sheet } from '../../sheet/src/public.ts'
import { deck } from '../../deck/src/public.ts'
import { doc } from '../../doc/src/public.ts'

const only = process.argv[2]
const said = (s) =>
  s === undefined
    ? '?'
    : s.enum
      ? s.enum.slice(0, 5).join('|')
      : s.const !== undefined
        ? JSON.stringify(s.const)
        : s.anyOf
          ? s.anyOf.map(said).join(' or ')
          : s.type === 'array'
            ? `[${said(s.items)}]`
            : s.type === 'object'
              ? `{${Object.keys(s.properties ?? {})
                  .slice(0, 6)
                  .join(',')}}`
              : (s.type ?? 'any')
const byEdit = new Map()
for (const [type, { edits }] of Object.entries({ sheet, deck, doc }))
  for (const e of edits) {
    if (e.input === undefined) continue
    const { properties = {} } = jsonSchema(e.input, 'input')
    const fields = Object.entries(properties).map(([name, s]) => `${name}: ${said(s)}`)
    byEdit.set(e.name, [...(byEdit.get(e.name) ?? []), `  ${type.padEnd(5)} ${fields.join(', ')}`])
  }
for (const [name, lines] of [...byEdit].sort(([a], [b]) => a.localeCompare(b)))
  if (only === undefined || name.includes(only)) console.log([name, ...lines].join('\n'))
