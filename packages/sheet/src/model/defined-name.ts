import { mostColumns } from './ids.ts'
import { columnPosition } from './address.ts'
type BadName = { readonly reason: 'bad_name'; readonly message: string }

const shape = /^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u,
  cell = /^([A-Za-z]{1,3})(\d+)$/,
  corner = /^(R\d*(C\d*)?|C\d*)$/i
export function whyBadName(name: string): BadName | undefined {
  const at = cell.exec(name),
    bad = (message: string): BadName => ({ reason: 'bad_name', message })
  if (name.length > 255) return bad('Excel allows 255 characters in a name')
  if (!shape.test(name))
    return bad(
      `Excel does not allow the name "${name}". A name begins with a letter or _, and holds only letters, numbers, _ and .`,
    )
  if (
    corner.test(name) ||
    (at !== null && columnPosition((at[1] ?? '').toUpperCase()) <= mostColumns && Number(at[2]) <= 1_048_576)
  )
    return bad(`"${name}" looks like the address of a cell. Choose another name`)
  return /^(true|false)$/i.test(name) ? bad(`"${name}" is a value. Choose another name`) : undefined
}
