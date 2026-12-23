export const version = '0.1.0-beta.1'

export function localTag(tag = version) {
  if (!/^[a-zA-Z0-9_][a-zA-Z0-9._-]{0,127}$/.test(tag)) throw new Error('Choose a valid local image tag')
  return tag
}
