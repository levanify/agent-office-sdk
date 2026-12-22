interface BadName {
  readonly reason: 'bad_name'
  readonly message: string
}
const bad = (message: string): BadName => ({ reason: 'bad_name', message })
export function sheetNameProblem(name: string): BadName | undefined {
  const letter = /[:\\/?*[\]]/.exec(name)
  if (name.trim() === '') return bad('A sheet needs a name')
  if (name.length > 31) return bad(`Excel allows 31 characters in the name of a sheet. "${name}" has ${name.length}`)
  if (letter !== null)
    return bad(`Excel does not allow ${letter[0]} in the name of a sheet. Leave out : \\ / ? * [ and ]`)
  if (name.startsWith("'") || name.endsWith("'")) return bad("The name of a sheet cannot begin or end with '")
  if (name.toLowerCase() === 'history') return bad('Excel keeps the name History for itself')
  return undefined
}
