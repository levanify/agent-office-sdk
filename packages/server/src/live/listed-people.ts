import { mostPeopleListed } from '@office/core'

export function listedPeople<T>(all: readonly T[]) {
  const others = all.length - mostPeopleListed
  return { people: all.slice(0, mostPeopleListed), ...(others > 0 ? { others } : {}) }
}
